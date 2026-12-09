/**
 * R2g: a model of proposals in one paragraph, independent of both engines. A proposal replaces a range of the
 * paragraph's original text; the visible text (inspect_document) is the original with every accepted and every still
 * pending proposal applied. Used by the scenario tests and the randomized decision test.
 */
import JSZip from 'jszip';
import { call, fixtureBytes, inspect, type Case } from './helpers';

export interface ModelProposal {
  start: number;
  end: number;
  newText: string;
  state: 'pending' | 'accepted' | 'rejected' | 'refused';
  changeId?: string;
}

/** a1-lo with its body replaced by the given paragraphs (plain runs, no revisions). */
export async function paragraphsDocument(texts: readonly string[]): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('a1-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const escape = (text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return bodyDocument(texts.map((text) => `<w:p><w:r><w:t xml:space="preserve">${escape(text)}</w:t></w:r></w:p>`).join(''));
}

/** R2h: a1-lo with its body replaced by the given XML (an imported document with revisions of its own). */
export async function bodyDocument(bodyXml: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('a1-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${bodyXml}<w:sectPr/></w:body>`));
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

/** The original with the given proposals applied (ranges are disjoint, in original coordinates). */
export function applied(original: string, proposals: readonly ModelProposal[]): string {
  let out = '';
  let at = 0;
  for (const p of [...proposals].sort((a, b) => a.start - b.start || a.end - b.end)) {
    out += original.slice(at, p.start) + p.newText;
    at = p.end;
  }
  return out + original.slice(at);
}

export const expectedVisible = (original: string, proposals: readonly ModelProposal[]) =>
  applied(original, proposals.filter((p) => p.state === 'pending' || p.state === 'accepted'));

function occurrences(haystack: string, needle: string): number[] {
  const found: number[] = [];
  for (let i = haystack.indexOf(needle); i >= 0; i = haystack.indexOf(needle, i + 1)) found.push(i);
  return found;
}

export async function anchorText(c: Case, anchorId: string): Promise<string> {
  return (await inspect(c)).anchors.find((a) => a.anchorId === anchorId)!.visibleText;
}

/** Proposes `p` on the anchor, addressing it by its place in the current visible text. */
export async function propose(c: Case, anchorId: string, original: string, all: ModelProposal[], p: ModelProposal): Promise<string | undefined> {
  const pending = all.filter((other) => other.state === 'pending');
  const visible = applied(original, pending);
  const shift = pending.filter((other) => other.end <= p.start).reduce((sum, other) => sum + other.newText.length - (other.end - other.start), 0);
  const oldText = original.slice(p.start, p.end);
  const occurrence = occurrences(visible, oldText).indexOf(p.start + shift) + 1;
  if (occurrence === 0) throw new Error(`model: "${oldText}" is not at ${p.start + shift} in "${visible}"`);
  const answer = await call(c, 'propose_edit', { anchorId, oldText, occurrence, newText: p.newText, reason: 'Test.' });
  all.push(p);
  if (answer.status === 'applied') {
    p.changeId = answer.changeId;
    return undefined;
  }
  p.state = 'refused';
  return answer.reason;
}

/** Decides `p`; a refusal must leave the visible text as it was. Returns the refusal sentence, if any. */
export async function decide(c: Case, anchorId: string, p: ModelProposal, action: 'accept' | 'reject'): Promise<string | undefined> {
  const before = await anchorText(c, anchorId);
  const { result } = await c.hub.resolveChange(c.docId, p.changeId!, action);
  if (result.status === 'applied') {
    p.state = action === 'accept' ? 'accepted' : 'rejected';
    return undefined;
  }
  const after = await anchorText(c, anchorId);
  if (after !== before) throw new Error(`a refused decision changed the text: "${before}" → "${after}" (${result.reason})`);
  return result.reason ?? 'refused';
}
