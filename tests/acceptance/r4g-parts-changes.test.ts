/**
 * R4g D4: zmiany sledzone innych autorow w naglowkach, stopkach i przypisach sa wypisane z nazwa czesci, blokuja eksport
 * czysty (z miejscem w zdaniu i na liscie blokad), nie blokuja eksportu ze zmianami, a narzedzia MCP edytuja tylko tresc
 * glowna (kotwice nie obejmuja tych czesci). Rozstrzyganie zmian w tych czesciach: silnik ooxml je przyjmuje, silnik folio
 * odmawia zdaniem, ktore mowi, ze to zmiana w naglowku, stopce lub przypisie.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { ENGINES, fixtureBytes, inspect, openCase } from './helpers';

const NAME = 'mec. Anna Nowak';

async function withForeignChangesOutsideBody(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  let id = 900;
  for (const name of ['word/header1.xml', 'word/footer1.xml', 'word/footnotes.xml']) {
    const xml = await zip.file(name)!.async('string');
    const ins = `<w:ins w:id="${id++}" w:author="Anna Kowalska" w:date="2026-01-01T00:00:00Z"><w:r><w:t>OBCA-${name}</w:t></w:r></w:ins>`;
    const next = xml.includes('</w:p>') ? xml.replace('</w:p>', `${ins}</w:p>`) : xml.replace(/<w:p\b([^>]*)\/>/, `<w:p$1>${ins}</w:p>`);
    assert.notEqual(next, xml);
    zip.file(name, next);
  }
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  test(`[${engine}] R4g D4 foreign changes in a header, a footer and a footnote are listed with their part and block the clean export only`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withForeignChangesOutsideBody());
    t.after(c.cleanup);
    const snapshot = await inspect(c) as unknown as { trackedChanges: Array<{ author: string; partName?: string; locationLabel: string; newText: string }>; cleanExportBlockers: string[]; clientExportBlockers: string[]; anchors: Array<{ visibleText: string }> };
    const foreign = snapshot.trackedChanges.filter((change) => change.author === 'Anna Kowalska');
    assert.deepEqual(foreign.map((change) => [change.partName, change.locationLabel]).sort(), [
      ['word/footer1.xml', 'Stopka 1'], ['word/footnotes.xml', 'Przypis 0'], ['word/header1.xml', 'Nagłówek 1'],
    ]);
    const sentence = /Eksport czysty \(\.final\.docx\) jest zablokowany: pozostały otwarte zmiany innych autorów \(liczba zmian: 3, autorzy: Anna Kowalska\)\. Miejsca poza treścią główną: Nagłówek 1, Przypis 0, Stopka 1\./;
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'clean', NAME), sentence);
    assert.ok(snapshot.cleanExportBlockers.some((entry) => sentence.test(entry)), 'the list of blockers carries the same sentence');
    assert.deepEqual(snapshot.clientExportBlockers, [], 'the redline export keeps the changes and goes out');
    await c.hub.exportForClient(c.docId, 'redline', NAME);
    assert.equal(snapshot.anchors.some((anchor) => anchor.visibleText.includes('OBCA-')), false, 'the editing tools of MCP address the main text only: no anchor in a header, footer or footnote');
  });

  test(`[${engine}] R4g D4 a decision on changes in a header, footer and footnote is applied cleanly by both engines`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withForeignChangesOutsideBody());
    t.after(c.cleanup);
    const changes = (await inspect(c)).trackedChanges as Array<{ changeId: string; partName?: string }>;
    const header = changes.find((change) => change.partName === 'word/header1.xml')!;
    const footer = changes.find((change) => change.partName === 'word/footer1.xml')!;
    const footnote = changes.find((change) => change.partName === 'word/footnotes.xml')!;

    const outHeader = await c.hub.resolveChange(c.docId, header.changeId, 'accept');
    assert.equal(outHeader.result.status, 'applied', outHeader.result.reason);
    const outFooter = await c.hub.resolveChange(c.docId, footer.changeId, 'reject');
    assert.equal(outFooter.result.status, 'applied', outFooter.result.reason);
    const outFootnote = await c.hub.resolveChange(c.docId, footnote.changeId, 'accept');
    assert.equal(outFootnote.result.status, 'applied', outFootnote.result.reason);

    // Once all 3 foreign story changes are resolved, clean export succeeds
    const clean = await c.hub.exportForClient(c.docId, 'clean', NAME);
    assert.equal(clean.leakAudit.passed, true);
  });
}
