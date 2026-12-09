/**
 * R7a-1: every plik zapisany przez Worda ma w docProps/core.xml element dcterms:modified. folio przy kazdym zapisie
 * ustawia w nim biezacy czas (rezip.js updateCoreProperties), a straznik zakresu uznawal to za zmiane czesci, ktorej
 * operacja nie dotyczy, wiec KAZDA edycja pliku z Worda byla odrzucana ("operacja zmieniłaby część pakietu docProps/core.xml").
 * Pliki z LibreOffice i z generatora nie maja dcterms:modified, dlatego do R7a nikt tego nie widzial.
 * Oczekiwane: edycja przechodzi, a zmienia sie tylko wartosc dcterms:modified (czas edycji, tak jak robi to Word);
 * autor, rewizja i reszta wlasciwosci zostaja.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, inspect, occurrenceOf, openCase } from './helpers';

const FIXTURE = 'umowa-o-dzielo-men';
const original = fs.readFileSync(path.join(import.meta.dirname, '..', 'fixtures', 'word', `${FIXTURE}.docx`));

for (const engine of ENGINES) {
  test(`[${engine}] R7a-1 an edit of a file saved by Word is applied; only dcterms:modified of docProps/core.xml may change`, async (t) => {
    const c = await openCase(engine, FIXTURE, LAWYER, original);
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const anchor = anchors.find((candidate) => /Wykonawca/.test(candidate.visibleText))!;
    const answer = await call(c, 'propose_edit', {
      anchorId: anchor.anchorId, ...occurrenceOf(anchor.visibleText, anchor.visibleText.indexOf('Wykonawca'), 9), newText: 'Wykonawca (zmiana)', reason: 'Zmiana testowa.',
    });
    assert.equal(answer.status, 'applied', answer.reason);
    await c.hub.saveWorkingCopy(c.docId);

    const before = await (await JSZip.loadAsync(original)).file('docProps/core.xml')!.async('string');
    const after = await (await JSZip.loadAsync(fs.readFileSync(c.workingPath))).file('docProps/core.xml')!.async('string');
    const withoutModified = (xml: string): string => xml.replace(/<dcterms:modified\b[^>]*>[^<]*<\/dcterms:modified>/, '');
    assert.equal(withoutModified(after), withoutModified(before), 'nothing but dcterms:modified differs');
    assert.match(after, /<dcterms:modified[^>]*>[^<]+<\/dcterms:modified>/, 'the element is still there');
  });
}
