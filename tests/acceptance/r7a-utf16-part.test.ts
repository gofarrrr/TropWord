/**
 * R7a-2: pliki z SharePointu (Word w administracji) maja w customXml czesci zapisane w UTF-16 (np. ArrayOfDocumentLink
 * z BOM FF FE); to dozwolone w OPC. folio-core czyta kazda czesc .xml jako UTF-8 (boundedArchive.readEntryString), wiec
 * przeglad zasobow XML odrzucal caly plik ("XML resource preflight could not safely scan malformed markup"), a hub
 * mowil "Pliku ... nie udalo sie odczytac". Plik, ktory Word otwiera, musi sie otworzyc w obu silnikach, a czesc musi
 * wyjsc z kopii roboczej i z pliku klienta bajt po bajcie taka, jaka weszla.
 * Dane syntetyczne: fikstura z LibreOffice plus czesc customXml napisana tutaj.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, occurrenceOf, openCase } from './helpers';

const PART = 'customXml/item7.xml';
const XML16 = '<?xml version="1.0" encoding="utf-16"?><ArrayOfDocumentLink xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema"/>';

function utf16le(text: string, bom: boolean): Uint8Array {
  const body = Buffer.from(text, 'utf16le');
  return bom ? Buffer.concat([Buffer.from([0xff, 0xfe]), body]) : body;
}

async function withUtf16Part(bom: boolean): Promise<{ bytes: Buffer; part: Uint8Array }> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const part = utf16le(XML16, bom);
  zip.file(PART, part);
  return { bytes: Buffer.from(await zip.generateAsync({ type: 'uint8array' })), part };
}

const partOf = async (bytes: Uint8Array): Promise<string | undefined> => {
  const entry = (await JSZip.loadAsync(bytes)).file(PART);
  return entry ? Buffer.from(await entry.async('uint8array')).toString('hex') : undefined;
};

for (const engine of ENGINES) {
  for (const bom of [true, false]) {
    test(`[${engine}] R7a-2 a package with a UTF-16 customXml part (${bom ? 'with' : 'without'} BOM) opens, takes an edit, and the part leaves byte for byte as it came`, async (t) => {
      const { bytes, part } = await withUtf16Part(bom);
      const c = await openCase(engine, 'umowa-lo', LAWYER, bytes);
      t.after(c.cleanup);
      const { anchors } = await inspect(c);
      const anchor = anchors.find((candidate) => /Strony/.test(candidate.visibleText))!;
      const answer = await call(c, 'propose_edit', {
        anchorId: anchor.anchorId, ...occurrenceOf(anchor.visibleText, anchor.visibleText.indexOf('Strony'), 6), newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
      });
      assert.equal(answer.status, 'applied', answer.reason);
      await c.hub.saveWorkingCopy(c.docId);
      assert.equal(await partOf(fs.readFileSync(c.workingPath)), Buffer.from(part).toString('hex'), 'working copy: the UTF-16 part is unchanged');
      const redline = await c.hub.exportForClient(c.docId, 'redline', 'mec. Anna Nowak');
      assert.equal(await partOf(fs.readFileSync(redline.outputPath)), Buffer.from(part).toString('hex'), 'klient: the UTF-16 part is unchanged');
    });
  }
}
