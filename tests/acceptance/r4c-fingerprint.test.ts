/**
 * R4c-C (Sol): potwierdzenie "do sprawdzenia" jest zwiazane z trescia zmian, nie tylko z numerem zmiany i wersja
 * dokumentu. Ten sam numer zmiany i ta sama wersja przy innej tresci (plik edytowany poza edytorem i otwarty ponownie)
 * nie moga przejsc.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, inspect, occurrenceOf, openCase, reopenCase, type Case } from './helpers';

interface Flagged { changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }

async function flaggedEdit(c: Case): Promise<void> {
  const { anchors } = await inspect(c);
  const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
  const edit = await call(c, 'propose_edit', {
    anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf('Strony'), 6),
    newText: 'Umawiające się strony, zgodnie z art. 999 k.c.,', reason: 'Zmiana testowa.',
  });
  assert.equal(edit.status, 'applied', edit.reason);
}

/** What the export screen sends: ids, revision and the fingerprints it showed. */
async function screenConfirmation(c: Case) {
  const snapshot = await inspect(c) as unknown as { docRevision: number; trackedChanges: Flagged[] };
  const flagged = snapshot.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification);
  return {
    flagged,
    options: {
      confirmFlaggedAcceptance: true,
      confirmedChangeIds: flagged.map((change) => change.changeId).sort(),
      confirmedDocRevision: snapshot.docRevision,
      confirmedFingerprints: Object.fromEntries(flagged.map((change) => [change.changeId, change.fingerprint ?? ''])),
    },
  };
}

for (const engine of ENGINES) {
  test(`[${engine}] R4c-C every change of the snapshot carries a content fingerprint and the export accepts the confirmation with it`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await flaggedEdit(c);
    const { flagged, options } = await screenConfirmation(c);
    assert.equal(flagged.length, 1);
    assert.match(flagged[0].fingerprint ?? '', /^[0-9a-f]{64}$/, 'inspect_document lists the fingerprint');
    const result = await c.hub.exportForClient(c.docId, 'clean', LAWYER, options as never);
    assert.equal(result.flaggedChangesAccepted, 1);
  });

  test(`[${engine}] R4c-C the same id and revision with another content of the change is refused with a sentence that counts the changed changes`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await flaggedEdit(c);
    const { flagged, options } = await screenConfirmation(c);
    const forged = { ...options, confirmedFingerprints: { [flagged[0].changeId]: 'a'.repeat(64) } };
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'clean', LAWYER, forged as never),
      /Treść zmian do sprawdzenia zmieniła się po potwierdzeniu \(liczba zmian ze zmienioną treścią: 1\)\. Otwórz okno eksportu ponownie i potwierdź jeszcze raz\./,
    );
    assert.equal(fs.existsSync(`${c.dir}/umowa-lo.final.docx`), false, 'a refusal writes no file');
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'clean', LAWYER, { ...options, confirmedFingerprints: undefined } as never),
      /Potwierdzenie nie wskazuje treści zmian do sprawdzenia\./,
    );
  });

  test(`[${engine}] R4c-C a file edited outside the editor under the same change id is refused even when ids and revision match`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await flaggedEdit(c);
    const before = await screenConfirmation(c);
    await c.hub.saveWorkingCopy(c.docId);
    const zip = await JSZip.loadAsync(fs.readFileSync(c.workingPath));
    const xml = await zip.file('word/document.xml')!.async('string');
    assert.ok(xml.includes('999'), 'the text of the change is in the working copy');
    zip.file('word/document.xml', xml.split('999').join('777'));
    fs.writeFileSync(c.workingPath, await zip.generateAsync({ type: 'nodebuffer' }));
    const reopened = await reopenCase(c);
    const after = await screenConfirmation(reopened);
    assert.equal(after.flagged.length, 1, 'the change is still flagged');
    // The old confirmation, moved onto the id and revision of the reopened document: only the content differs.
    const stale = {
      ...after.options,
      confirmedFingerprints: { [after.flagged[0].changeId]: Object.values(before.options.confirmedFingerprints)[0] },
    };
    await assert.rejects(
      () => reopened.hub.exportForClient(reopened.docId, 'clean', LAWYER, stale as never),
      /Treść zmian do sprawdzenia zmieniła się po potwierdzeniu \(liczba zmian ze zmienioną treścią: 1\)/,
    );
    const result = await reopened.hub.exportForClient(reopened.docId, 'clean', LAWYER, after.options as never);
    assert.equal(result.flaggedChangesAccepted, 1, 'a fresh confirmation of the new content is accepted');
  });
}
