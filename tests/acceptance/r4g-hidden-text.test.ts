/**
 * R4g B4: tekst ukryty (w:vanish, w:specVanish, w:webHidden) w tresci, naglowkach, stopkach, przypisach i komentarzach.
 * Oba eksporty wymieniaja go jako blokade z miejscem ("tekst ukryty"), eksport bez decyzji prawnika odmawia, prawnik moze
 * tekst usunac z pliku albo zachowac go jawna decyzja zwiazana z odciskiem tego, co widzial. Dane syntetyczne.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, fixtureBytes, inspect, loadParts, openCase, partText } from './helpers';

const NAME = 'mec. Anna Nowak';

/** Puts a hidden run at the end of the first paragraph of the part (or into the first empty paragraph). */
function withHiddenRun(xml: string, text: string, property = '<w:vanish/>'): string {
  const run = `<w:r><w:rPr>${property}</w:rPr><w:t>${text}</w:t></w:r>`;
  if (xml.includes('</w:p>')) return xml.replace('</w:p>', `${run}</w:p>`);
  return xml.replace(/<w:p\b([^>]*)\/>/, `<w:p$1>${run}</w:p>`);
}

async function hiddenIn(fixture: string, parts: Record<string, [string, string?]>): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes(fixture));
  for (const [name, [text, property]] of Object.entries(parts)) {
    const xml = await zip.file(name)!.async('string');
    const changed = withHiddenRun(xml, text, property);
    assert.notEqual(changed, xml, `${name} got the hidden run`);
    zip.file(name, changed);
  }
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

const SECRETS = {
  'word/document.xml': ['TAJNE-TRESC'],
  'word/header1.xml': ['TAJNE-NAGLOWEK', '<w:webHidden/>'],
  'word/footer1.xml': ['TAJNE-STOPKA', '<w:specVanish/>'],
  'word/footnotes.xml': ['TAJNE-PRZYPIS'],
} as Record<string, [string, string?]>;

interface HiddenInfo { places: number; locations: string[]; message: string; fingerprint: string }
const hiddenOf = async (c: { hub: { executeMcpTool: (name: string, args: Record<string, unknown>) => Promise<unknown> }; docId: string }): Promise<{ hiddenText?: HiddenInfo; clientExportBlockers: string[]; cleanExportBlockers: string[] }> =>
  await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as never;

for (const engine of ENGINES) {
  test(`[${engine}] R4g B4 hidden text in the body, header, footer and footnote is a blocker of both exports with its places`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await hiddenIn('umowa-lo', SECRETS));
    t.after(c.cleanup);
    const lists = await hiddenOf(c);
    assert.equal(lists.hiddenText?.places, 4);
    for (const list of [lists.clientExportBlockers, lists.cleanExportBlockers]) {
      const sentence = list.find((entry) => /tekst ukryty/.test(entry));
      assert.ok(sentence, `a blocker with "tekst ukryty": ${JSON.stringify(list)}`);
      assert.match(sentence, /liczba miejsc: 4/);
      for (const place of ['treść główna: 1', 'nagłówek (word/header1.xml): 1', 'stopka (word/footer1.xml): 1', 'przypisy dolne (word/footnotes.xml): 1']) {
        assert.ok(sentence.includes(place), `${place} in "${sentence}"`);
      }
      assert.match(sentence, /nie w stylach/, 'the sentence says what was checked and what was not');
    }
    for (const mode of ['redline', 'clean'] as const) {
      await assert.rejects(() => c.hub.exportForClient(c.docId, mode, NAME), /Dokument zawiera tekst ukryty \(liczba miejsc: 4\)/);
    }
    assert.equal(fs.existsSync(`${c.dir}/umowa-lo.klient.docx`), false);
    assert.equal(fs.existsSync(`${c.dir}/umowa-lo.final.docx`), false);
  });

  test(`[${engine}] R4g B4 the lawyer removes the hidden text: it is not in either file, the rest of the text is, the decision is in the log`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await hiddenIn('umowa-lo', SECRETS));
    t.after(c.cleanup);
    const info = (await hiddenOf(c)).hiddenText!;
    const before = partText(await loadParts(c.original), 'word/document.xml').replace(/<[^>]+>/g, '');
    for (const mode of ['redline', 'clean'] as const) {
      const out = await c.hub.exportForClient(c.docId, mode, NAME, { hiddenText: { action: 'remove', fingerprint: info.fingerprint } });
      assert.deepEqual((out as unknown as { hiddenText: unknown }).hiddenText, { action: 'remove', places: 4, remaining: 0 });
      const parts = await loadParts(fs.readFileSync(out.outputPath));
      for (const [name, bytes] of parts) assert.equal(Buffer.from(bytes).toString('utf8').includes('TAJNE-'), false, `${mode}: no secret in ${name}`);
      const text = partText(parts, 'word/document.xml').replace(/<[^>]+>/g, '');
      assert.equal(text, before.replace('TAJNE-TRESC', ''), `${mode}: the visible text is the same without the hidden run`);
    }
    assert.ok(c.hub.getSessionLogs(c.docId).some((entry) => /Tekst ukryty \(liczba miejsc przed eksportem: 4\): usunięto z pliku; w pliku wynikowym sprawdzono ponownie, zostało miejsc: 0/.test(entry.summary)));
    await c.hub.saveWorkingCopy(c.docId);
    const working = await loadParts(fs.readFileSync(c.workingPath));
    assert.ok(partText(working, 'word/document.xml').includes('TAJNE-TRESC'), 'the working copy keeps the text');
  });

  test(`[${engine}] R4g B4 keeping the hidden text needs an explicit decision bound to what the lawyer saw`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await hiddenIn('umowa-lo', SECRETS));
    t.after(c.cleanup);
    const info = (await hiddenOf(c)).hiddenText!;
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { hiddenText: { action: 'keep', fingerprint: 'inny-odcisk' } }), /Ukryty tekst w dokumencie zmienił się po decyzji/);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { hiddenText: { action: 'zachowaj', fingerprint: info.fingerprint } } as never), /action \(remove lub keep\)/);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { hiddenText: { action: 'keep', fingerprint: info.fingerprint } });
    assert.ok(partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/document.xml').includes('TAJNE-TRESC'), 'kept on purpose');
    assert.ok(c.hub.getSessionLogs(c.docId).some((entry) => /zachowano w pliku na decyzję prawnika/.test(entry.summary)));
  });

  test(`[${engine}] R4g B4 hidden text in a comment is found; a run with the hiding switched off is not hidden text`, async (t) => {
    const withComment = await hiddenIn('recenzja-lo', { 'word/comments.xml': ['TAJNE-KOMENTARZ'] });
    const c = await openCase(engine, 'recenzja-lo', undefined, withComment);
    t.after(c.cleanup);
    const lists = await hiddenOf(c);
    assert.equal(lists.hiddenText?.places, 1);
    assert.ok(lists.hiddenText!.locations.some((place) => /^komentarze \(word\/comments\.xml\): 1$/.test(place)), JSON.stringify(lists.hiddenText));
    assert.ok(lists.clientExportBlockers.some((entry) => /tekst ukryty/.test(entry)));

    const off = await openCase(engine, 'umowa-lo', undefined, await hiddenIn('umowa-lo', { 'word/document.xml': ['WIDOCZNY', '<w:vanish w:val="0"/><w:webHidden w:val="false"/>'] }));
    t.after(off.cleanup);
    const offLists = await hiddenOf(off);
    assert.equal(offLists.hiddenText, undefined);
    assert.equal(offLists.clientExportBlockers.some((entry) => /tekst ukryty/.test(entry)), false);
  });
}

void inspect;
