/**
 * T-22 (EKS-07, EKS-08): listy blokad obu eksportow sa liczone ta sama analiza co sam eksport, wiec dla kazdego trybu
 * i kazdego silnika: lista pusta <=> eksport sie udaje. Zero przypadkow "przycisk aktywny, odmowa po kliknieciu".
 * Przypadki: pliki z edytora (a1, umowa, recenzja, fx5, genb), pliki po edycjach, i przypadki generowane przez
 * dopisanie tozsamosci Asystenta w miejscach, ktorych eksport nie zamienia.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { ENGINES, call, fixtureBytes, inspect, occurrenceOf, openCase, type Case } from './helpers';

const FIXTURES = ['a1-lo', 'umowa-lo', 'recenzja-lo', 'fx5-lo', 'genb-gen'] as const;
const LAWYER = 'r.pr. Jan Kowalski';

async function mutated(fixture: string, mutate: (zip: JSZip) => Promise<void> | void): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes(fixture));
  await mutate(zip);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

interface Lists { clientExportBlockers: string[]; cleanExportBlockers: string[] }

async function checkListsAgainstExport(c: Case, label: string): Promise<{ redline: boolean; clean: boolean }> {
  const lists = await inspect(c) as unknown as Lists;
  const outcome = { redline: false, clean: false };
  for (const [mode, list] of [['redline', lists.clientExportBlockers], ['clean', lists.cleanExportBlockers]] as const) {
    let error: Error | undefined;
    try {
      await c.hub.exportForClient(c.docId, mode, LAWYER);
    } catch (caught) {
      error = caught as Error;
    }
    outcome[mode] = !error;
    assert.equal(list.length === 0, !error, `${label} ${mode}: list ${JSON.stringify(list)} versus export ${error ? `refused: ${error.message}` : 'succeeded'}`);
    for (const sentence of list) assert.ok(sentence.length > 20 && /[.!]$/.test(sentence.trim()), `${label} ${mode}: a full sentence, got "${sentence}"`);
  }
  return outcome;
}

for (const engine of ENGINES) {
  for (const fixture of FIXTURES) {
    test(`[${engine}] T-22 ${fixture}: each list is empty exactly when its export succeeds`, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      await checkListsAgainstExport(c, fixture);
    });
  }

  test(`[${engine}] T-22 after an edit by the assistant the lists still agree with both exports`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
    const edit = await call(c, 'propose_edit', {
      anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf('Strony'), 6), newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
    });
    assert.equal(edit.status, 'applied', edit.reason);
    const outcome = await checkListsAgainstExport(c, 'edited umowa-lo');
    assert.deepEqual(outcome, { redline: true, clean: true });
  });

  test(`[${engine}] T-22 the foreign changes of recenzja-lo block the clean export only, and the list says so before the click`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const lists = await inspect(c) as unknown as Lists;
    assert.deepEqual(lists.clientExportBlockers, []);
    assert.equal(lists.cleanExportBlockers.length > 0, true);
    assert.match(lists.cleanExportBlockers.join(' '), /Jan Kowalski/, 'the sentence names the author');
    assert.match(lists.cleanExportBlockers.join(' '), /liczba zmian: \d+/, 'and counts the changes');
  });

  const generated: Array<[string, (zip: JSZip) => Promise<void> | void]> = [
    ['assistant identity in a custom property it does not replace', async (zip) => {
      zip.file('customXml/item9.xml', '<?xml version="1.0" encoding="UTF-8"?><root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x w:author="Asystent"/></root>');
    }],
    ['assistant userId in people.xml', async (zip) => {
      zip.file('word/people.xml', '<?xml version="1.0" encoding="UTF-8"?><w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Asystent"><w15:presenceInfo w15:providerId="None" w15:userId="Asystent"/></w15:person></w15:people>');
    }],
    ['a revision without an author', async (zip) => {
      const xml = await zip.file('word/document.xml')!.async('string');
      zip.file('word/document.xml', xml.replace('</w:body>', '<w:p><w:ins w:id="901"><w:r><w:t>Bez autora</w:t></w:r></w:ins></w:p></w:body>'));
    }],
  ];
  for (const [label, mutate] of generated) {
    test(`[${engine}] T-22 generated case (${label}): list empty if and only if the export succeeds`, async (t) => {
      const c = await openCase(engine, 'umowa-lo', LAWYER, await mutated('umowa-lo', mutate));
      t.after(c.cleanup);
      await checkListsAgainstExport(c, label);
    });
  }
}
