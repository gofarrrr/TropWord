/**
 * R3c item 3 (Sol's review of R3b): ordinary editing in the window must be saved, and a decision hidden in an
 * ordinary edit must still be refused. The window's XML is built the way Word and folio track it:
 * - Enter in the middle of a paragraph = the first half's paragraph mark is an inserted mark (w:pPr/w:rPr/w:ins),
 *   the second half is a new paragraph (new w14:paraId);
 * - join = the first paragraph's mark is a deleted mark; whole-paragraph delete = every run in w:del plus the mark.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { movedOrResolvedMessage } from '../../src/hub/editor-save-identity';
import { ENGINES, LAWYER, call, inspect, openCase, type Case } from './helpers';
import { windowEdit } from './window-sim';

const DATE = 'w:date="2026-12-04T10:00:00Z"';
let nextId = 9800;
const markRevision = (kind: 'ins' | 'del') => `<w:${kind} w:id="${nextId++}" w:author="${LAWYER}" ${DATE}/>`;

async function mutateDocumentXml(bytes: Uint8Array, change: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
  const next = change(xml);
  assert.notEqual(next, xml, 'the mutation changed the document');
  zip.file('word/document.xml', next);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function paragraphAround(xml: string, at: number) {
  const start = Math.max(xml.lastIndexOf('<w:p ', at), xml.lastIndexOf('<w:p>', at));
  const openEnd = xml.indexOf('>', start) + 1;
  const pPr = /^<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(xml.slice(openEnd))?.[0] ?? '';
  const end = xml.indexOf('</w:p>', at) + '</w:p>'.length;
  return { start, openEnd, open: xml.slice(start, openEnd), pPr, end };
}

/** Adds a paragraph-mark revision (inserted or deleted mark) to a w:pPr. */
function withMark(pPr: string, kind: 'ins' | 'del'): string {
  const mark = markRevision(kind);
  if (!pPr) return `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`;
  if (/<w:rPr>/.test(pPr)) return pPr.replace('<w:rPr>', `<w:rPr>${mark}`);
  if (/<w:rPr\/>/.test(pPr)) return pPr.replace('<w:rPr/>', `<w:rPr>${mark}</w:rPr>`);
  return pPr.replace('</w:pPr>', `<w:rPr>${mark}</w:rPr></w:pPr>`);
}

/**
 * Enter at `at`: inside a w:t (inText) or at a boundary between children of the paragraph. The first half keeps
 * the paraId and gets the inserted mark; the second half is a new paragraph.
 */
function splitAt(xml: string, at: number, inText: boolean, newParaId = '7E0000A1'): string {
  const p = paragraphAround(xml, at);
  const newOpen = p.open.replace(/w14:paraId="[0-9A-Fa-f]+"/, `w14:paraId="${newParaId}"`).replace(/w14:textId="[0-9A-Fa-f]+"/, 'w14:textId="7E0000B1"');
  let middle = `</w:p>${newOpen}${p.pPr}`;
  if (inText) {
    const run = Math.max(xml.lastIndexOf('<w:r>', at), xml.lastIndexOf('<w:r ', at));
    const runOpenEnd = xml.indexOf('>', run) + 1;
    const rPr = /^(?:<w:rPr\b[\s\S]*?<\/w:rPr>|<w:rPr\/>)/.exec(xml.slice(runOpenEnd))?.[0] ?? '';
    middle = `</w:t></w:r>${middle}<w:r>${rPr}<w:t xml:space="preserve">`;
  }
  return xml.slice(0, p.openEnd) + withMark(p.pPr, 'ins') + xml.slice(p.openEnd + p.pPr.length, at) + middle + xml.slice(at);
}

function splitInText(xml: string, before: string): string {
  const at = xml.indexOf(before);
  assert.ok(at > 0, `found ${before}`);
  return splitAt(xml, at, true);
}

/** Join: the paragraph that holds `text` loses its mark (tracked deleted mark). */
function joinWithNext(xml: string, text: string): string {
  const p = paragraphAround(xml, xml.indexOf(text));
  return xml.slice(0, p.openEnd) + withMark(p.pPr, 'del') + xml.slice(p.openEnd + p.pPr.length);
}

/** Whole-paragraph delete: every run in a lawyer w:del (w:t → w:delText) plus the deleted mark. */
function deleteParagraph(xml: string, text: string): string {
  const p = paragraphAround(xml, xml.indexOf(text));
  const body = xml.slice(p.openEnd + p.pPr.length, p.end - '</w:p>'.length)
    .replace(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g, (run) => `<w:del w:id="${nextId++}" w:author="${LAWYER}" ${DATE}>${run.replace(/<w:t(\s[^>]*)?>/g, '<w:delText xml:space="preserve">').replace(/<\/w:t>/g, '</w:delText>')}</w:del>`);
  return xml.slice(0, p.openEnd) + withMark(p.pPr, 'del') + body + xml.slice(p.end - '</w:p>'.length);
}

async function saveMutation(c: Case, change: (xml: string) => string) {
  const wc = await c.hub.getWorkingCopy(c.docId);
  return c.hub.editorSave(c.docId, wc.docRevision, await mutateDocumentXml(wc.bytes, change));
}

const why = (answer: { status: string } & ({ reason: string } | object)) => ('reason' in answer ? answer.reason : '');

async function withAssistantEdit(c: Case): Promise<void> {
  const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
  const agent = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Trzy egzemplarze' });
  assert.equal(agent.status, 'applied', agent.reason);
}

/** Index of the first assistant revision element in the paragraph that holds `text`. */
function firstAssistantRevision(xml: string, text: string): number {
  const p = paragraphAround(xml, xml.indexOf(text));
  const inside = xml.slice(p.start, p.end);
  const at = inside.search(/<w:(ins|del)\b[^>]*w:author="Asystent"/);
  assert.ok(at > 0, 'the assistant change is in the paragraph');
  return p.start + at;
}

for (const engine of ENGINES) {
  test(`[${engine}] R3c Enter in the middle of a paragraph (review mode) is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const answer = await saveMutation(c, (xml) => splitInText(xml, '14 dni od dnia'));
    assert.equal(answer.status, 'applied', why(answer));
    const texts = (await inspect(c)).anchors.map((a) => a.visibleText);
    assert.ok(texts.some((text) => text.startsWith('14 dni od dnia')), 'the second half is its own paragraph');
  });

  test(`[${engine}] R3c Enter right before an assistant proposal is saved and the proposal stays`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await withAssistantEdit(c);
    const before = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent').length;
    const answer = await saveMutation(c, (xml) => splitAt(xml, firstAssistantRevision(xml, 'egzemplarzach'), false));
    assert.equal(answer.status, 'applied', why(answer));
    assert.equal((await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent').length, before);
  });

  test(`[${engine}] R3c Backspace over the whole of the lawyer's own saved insertion is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    let wc = await c.hub.getWorkingCopy(c.docId);
    const first = await c.hub.editorSave(c.docId, wc.docRevision, await windowEdit(wc.bytes, anchor.anchorId, '14 dni', '21 dni', LAWYER));
    assert.equal(first.status, 'applied', why(first));
    wc = await c.hub.getWorkingCopy(c.docId);
    const answer = await saveMutation(c, (xml) => xml.replace(
      new RegExp(`<w:ins\\b[^>]*w:author="${LAWYER.replace(/\./g, '\\.')}"[^>]*>(?:(?!</w:ins>)[\\s\\S])*?21(?:(?!</w:ins>)[\\s\\S])*?</w:ins>`), ''));
    assert.equal(answer.status, 'applied', why(answer));
    assert.ok(!(await inspect(c)).anchors.some((a) => a.visibleText.includes('21 dni')));
  });

  test(`[${engine}] R3c rejecting an assistant insertion while typing elsewhere in the same paragraph is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await withAssistantEdit(c);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const wc = await c.hub.getWorkingCopy(c.docId);
    const typed = await windowEdit(wc.bytes, anchor.anchorId, 'egzemplarzach', 'kopiach', LAWYER);
    const rejected = await mutateDocumentXml(typed, (xml) => xml.replace(/<w:ins\b[^>]*w:author="Asystent"[^>]*>(?:(?!<\/w:ins>)[\s\S])*?<\/w:ins>/, ''));
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, rejected);
    assert.equal(answer.status, 'rejected');
    const count = Number(/liczba zmian: (\d+)/.exec(why(answer))?.[1]);
    assert.equal(why(answer), movedOrResolvedMessage(count, 'Asystent'));
    assert.ok((await inspect(c)).trackedChanges.some((change) => change.author === 'Asystent'), 'the assistant change stays');
  });

  test(`[${engine}] R3c (no regression) join of two paragraphs is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const answer = await saveMutation(c, (xml) => joinWithNext(xml, 'Termin płatności'));
    assert.equal(answer.status, 'applied', why(answer));
  });

  test(`[${engine}] R3c (no regression) deleting a whole paragraph is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const answer = await saveMutation(c, (xml) => deleteParagraph(xml, 'Termin płatności'));
    assert.equal(answer.status, 'applied', why(answer));
  });

  test(`[${engine}] R3c (no regression) typing beside an assistant proposal in the same paragraph is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await withAssistantEdit(c);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const wc = await c.hub.getWorkingCopy(c.docId);
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, await windowEdit(wc.bytes, anchor.anchorId, 'egzemplarzach', 'kopiach', LAWYER));
    assert.equal(answer.status, 'applied', why(answer));
  });
}
