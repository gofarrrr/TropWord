/**
 * R4h B4: okno eksportu pokazuje poczatek ukrytego tekstu z miejscem, a dziennik mowi, co naprawde zostalo w pliku wynikowym.
 * Ukryty tekst tylko w komentarzu, ktory eksport i tak usuwa, nie jest "zachowany".
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, call, fixtureBytes, inspect, loadParts, openCase, partText, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const LONG = 'TAJNE-POCZATEK ' + 'dlugi ukryty tekst '.repeat(12) + 'TAJNE-KONIEC';

interface Info { places: number; message: string; fingerprint: string; locations: string[]; previews?: string[] }

async function withHiddenBody(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const next = xml.replace('</w:p>', `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${LONG}</w:t></w:r></w:p>`);
  assert.notEqual(next, xml);
  zip.file('word/document.xml', next);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

/** The assistant's comment gets a hidden run, as if it were typed so in the window. */
async function hideInAssistantComment(c: Case): Promise<void> {
  const { anchors } = await inspect(c);
  const root = await call(c, 'propose_comment', { anchorId: anchors[0].anchorId, quote: anchors[0].visibleText.slice(0, 6), body: 'TAJNE-W-KOMENTARZU', category: 'risk' });
  assert.equal(root.status, 'applied', root.reason);
  const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  const comments = await zip.file('word/comments.xml')!.async('string');
  const changed = comments.replace(/<w:r>(<w:rPr>)?/g, (_match, properties) => properties ? '<w:r><w:rPr><w:vanish/>' : '<w:r><w:rPr><w:vanish/></w:rPr>');
  assert.notEqual(changed, comments, 'the run of the comment is hidden');
  zip.file('word/comments.xml', changed);
  const saved = await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' }));
  assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
}

for (const engine of ENGINES) {
  test(`[${engine}] R4h B4 the export screen gets the start of the hidden text with its place, a long text is cut`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withHiddenBody());
    t.after(c.cleanup);
    const info = (await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { hiddenText?: Info }).hiddenText!;
    assert.ok(info.previews && info.previews.length === 1, JSON.stringify(info.previews));
    assert.match(info.previews![0], /^treść główna: „TAJNE-POCZATEK /);
    assert.ok(info.previews![0].endsWith('…”'), 'cut with an ellipsis');
    assert.equal(info.previews![0].includes('TAJNE-KONIEC'), false, 'the end of a long text is not shown');
  });

  test(`[${engine}] R4h B4 hidden text kept in the body is logged with the number found again in the final file`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withHiddenBody());
    t.after(c.cleanup);
    const info = (await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { hiddenText?: Info }).hiddenText!;
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { hiddenText: { action: 'keep', fingerprint: info.fingerprint } });
    assert.ok(partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/document.xml').includes('TAJNE-POCZATEK'));
    assert.ok(c.hub.getSessionLogs(c.docId).some((entry) => /zachowano w pliku na decyzję prawnika 1 z 1 miejsc/.test(entry.summary)));
  });

  test(`[${engine}] R4h B4 hidden text only in a comment the export removes is not logged as kept`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await hideInAssistantComment(c);
    const info = (await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { hiddenText?: Info }).hiddenText!;
    assert.ok(info, 'the hidden text of the comment is found');
    assert.match(info.previews?.[0] ?? '', /^komentarze \(word\/comments\.xml\): „TAJNE-W-KOMENTARZU”/);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { hiddenText: { action: 'keep', fingerprint: info.fingerprint } });
    assert.equal(partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/comments.xml').includes('TAJNE-W-KOMENTARZU'), false, 'the comment is out');
    const logs = c.hub.getSessionLogs(c.docId).map((entry) => entry.summary).filter((summary) => /Tekst ukryty/.test(summary));
    assert.equal(logs.length, 1);
    assert.equal(/zachowano w pliku/.test(logs[0]), false, logs[0]);
    assert.match(logs[0], /był tylko w komentarzach, które eksport usunął z pliku; w pliku wynikowym sprawdzono ponownie, nie ma tekstu ukrytego/);
  });
}
