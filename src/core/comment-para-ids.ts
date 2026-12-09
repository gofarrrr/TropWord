import JSZip from 'jszip';
import { applyXmlEdits, type XmlEdit } from './ooxml-structure';
import { findCommentParts } from './comment-parts';
import { w14Prefixes } from './para-ids';
import { xmlPartNames } from './xml-parts';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';
import { flattenScoped, isWordElement, scopedAttribute, scopeXml, word14Namespace } from './xml-scope';

/**
 * R4j: the identity of a comment is the w14:paraId of its paragraph. Word links a thread by it (commentsExtended paraIdParent),
 * not by w:id. A paraId is usable as an identity when it is unique in the whole package and below 0x80000000 (the rule of the
 * format; the validators do not catch a duplicate, so it is checked here). Elements are read by the namespace they resolve to,
 * whatever prefix the part gives them, so a paragraph written as `<foo:p>` counts.
 */
export const isUsableParaIdValue = (id: string): boolean => /^[0-9A-Fa-f]{1,8}$/.test(id) && parseInt(id, 16) < 0x80000000;

/** How many paragraphs ({wordprocessingml}p) of the package carry each w14:paraId (upper case). */
export async function countParagraphParaIds(zip: JSZip): Promise<Map<string, number>> {
  const counts = new Map<string, number>();
  for (const name of await xmlPartNames(zip)) {
    const xml = decodeXmlBytes(await zip.file(name)!.async('uint8array'), false);
    if (!/paraId/i.test(xml)) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      if (!isWordElement(element, 'p')) continue;
      const id = scopedAttribute(element, [word14Namespace], 'paraId');
      if (id) counts.set(id.toUpperCase(), (counts.get(id.toUpperCase()) ?? 0) + 1);
    }
  }
  return counts;
}

const W14 = word14Namespace;
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/**
 * The package with a usable w14:paraId on every paragraph of every comment: the ones that have none, an invalid one or one that
 * the package repeats get a fresh one from a fixed counter, so the same bytes always give the same ids. The comment keeps its
 * paragraph, text and number; commentsExtended and commentsIds, which name a comment by its paraId, are left as they are (an
 * entry for an id that was missing or repeated stays without a partner, which Word ignores). Returns the same bytes when
 * every comment paragraph is fine. The ids are written into the working copy once, like the ones of the body.
 */
export async function withCommentParaIds(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = (await findCommentParts(zip)).comments;
  if (parts.length === 0) return bytes;
  const counts = await countParagraphParaIds(zip);
  // Every id the package names anywhere (also the w15 attributes of commentsExtended and commentsIds) is not given again.
  const used = new Set(counts.keys());
  for (const name of await xmlPartNames(zip)) {
    const xml = decodeXmlBytes(await zip.file(name)!.async('uint8array'), false);
    for (const match of xml.matchAll(/\s[\w.-]+:paraId(?:Parent)?\s*=\s*["']([0-9A-Fa-f]+)["']/g)) used.add(match[1].toUpperCase());
  }
  let counter = 0x30000000;
  const fresh = (): string => {
    let id: string;
    do {
      counter += 1;
      id = counter.toString(16).toUpperCase().padStart(8, '0');
    } while (used.has(id));
    used.add(id);
    return id;
  };
  let changed = false;
  const keptInComments = new Set<string>();
  for (const name of parts) {
    const entry = zip.file(name);
    if (!entry) continue;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const roots = scopeXml(xml);
    const paragraphs = flattenScoped(roots).filter((element) => isWordElement(element, 'comment'))
      .flatMap((comment) => flattenScoped(comment.children).filter((child) => isWordElement(child, 'p')));
    const here = new Map<string, number>();
    for (const paragraph of paragraphs) {
      const id = scopedAttribute(paragraph, [W14], 'paraId')?.toUpperCase();
      if (id) here.set(id, (here.get(id) ?? 0) + 1);
    }
    const prefixes = w14Prefixes(xml);
    const prefix = [...prefixes][0] ?? 'w14';
    const edits: XmlEdit[] = [];
    for (const paragraph of paragraphs) {
      const id = scopedAttribute(paragraph, [W14], 'paraId')?.toUpperCase();
      const elsewhere = id ? (counts.get(id) ?? 0) - (here.get(id) ?? 0) : 0;
      if (id && isUsableParaIdValue(id) && elsewhere === 0 && !keptInComments.has(id)) {
        keptInComments.add(id);
        continue;
      }
      const open = xml.slice(paragraph.span.start, paragraph.span.openEnd)
        .replace(/\s([\w.-]+):paraId\s*=\s*(?:"[^"]*"|'[^']*')/g, (whole, attributePrefix: string) => (prefixes.has(attributePrefix) ? '' : whole));
      const next = open.replace(/^<[^\s>/]+/, (name) => `${name} ${prefix}:paraId="${fresh()}"`);
      edits.push({ span: { start: paragraph.span.start, end: paragraph.span.openEnd }, replacement: next });
    }
    if (edits.length === 0) continue;
    const root = roots[0];
    let rootOpen = xml.slice(root.span.start, root.span.openEnd);
    const original = rootOpen;
    if (prefixes.size === 0) rootOpen = rootOpen.replace(/\/?>$/, (end) => ` xmlns:w14="${W14}"${end}`);
    if (!/\sxmlns:mc\s*=/.test(rootOpen)) rootOpen = rootOpen.replace(/\/?>$/, (end) => ` xmlns:mc="${MC}"${end}`);
    const ignorable = /\smc:Ignorable\s*=\s*"([^"]*)"/.exec(rootOpen);
    if (!ignorable) rootOpen = rootOpen.replace(/\/?>$/, (end) => ` mc:Ignorable="w14"${end}`);
    else if (!ignorable[1].split(/\s+/).includes(prefix)) rootOpen = rootOpen.replace(ignorable[0], ` mc:Ignorable="${`${ignorable[1]} ${prefix}`.trim()}"`);
    if (rootOpen !== original) edits.push({ span: { start: root.span.start, end: root.span.openEnd }, replacement: rootOpen });
    zip.file(name, declaredAsUtf8(applyXmlEdits(xml, edits)), { date: entry.date, createFolders: false });
    changed = true;
  }
  if (!changed) return bytes;
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
