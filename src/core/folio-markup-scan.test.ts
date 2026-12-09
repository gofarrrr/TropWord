import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { exportBytesForClient, scanDocxZipForLeaks } from './export-layer';
import { describeLeak } from '../hub/hub-service';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const HISTORY = 'urn:stella:folio:review-history:1';

test('R4 the leak scan has a class for the editing tool: what the strip missed blocks the export, with its own sentence', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W} xmlns:folio="${HISTORY}"><w:body><w:p><w:ins w:id="1" w:author="a" folio:kept="1"/></w:p></w:body></w:document>`);
  const clean = new JSZip();
  clean.file('word/document.xml', `<w:document ${W}><w:body><w:p/></w:body></w:document>`);
  const dirty = await zip.generateAsync({ type: 'uint8array' });
  const audit = await scanDocxZipForLeaks(dirty, ['Asystent']);
  assert.equal(audit.passed, false);
  assert.equal(audit.leaks.length, 1);
  assert.equal(audit.leaks[0].positionClass, 'tool');
  assert.equal(audit.leaks[0].file, 'word/document.xml');
  assert.equal(describeLeak(audit.leaks[0], 'doc_1', []), 'word/document.xml — ślad narzędzia edycji (przestrzeń nazw „urn:stella:folio…”), liczba wystąpień w eksporcie: 1.');
  // The original may hold the trace too (a file already saved by the tool): the export still must not.
  assert.equal((await scanDocxZipForLeaks(dirty, ['Asystent'], dirty)).passed, false);
  assert.equal((await scanDocxZipForLeaks(await clean.generateAsync({ type: 'uint8array' }), ['Asystent'])).passed, true);
});

test('R4b the leak scan finds the folio namespace also when its URI is written with character references', async () => {
  const zip = new JSZip();
  zip.file('docProps/app.xml', '<Properties xmlns:folio="urn:stella:&#102;olio:review-history:1"><Application folio:kept="1">x</Application></Properties>');
  const audit = await scanDocxZipForLeaks(await zip.generateAsync({ type: 'uint8array' }), ['Asystent']);
  assert.equal(audit.passed, false);
  assert.deepEqual(audit.leaks.map((leak) => [leak.file, leak.positionClass]), [['docProps/app.xml', 'tool']]);
});

test('R4b the export strips the folio markup of any XML part, also when the namespace URI is encoded', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W}><w:body><w:p><w:r><w:t>Umowa</w:t></w:r></w:p></w:body></w:document>`);
  zip.file('docProps/app.xml', '<Properties xmlns:folio="urn:stella:&#102;olio:review-history:1"><Application folio:resolutionJoins="{}">x</Application></Properties>');
  const exported = await exportBytesForClient(await zip.generateAsync({ type: 'uint8array' }), {
    mode: 'redline', lawyerAuthor: 'Jan Kowalski', forbiddenLeakTokens: ['Asystent'], cleanRevisionAuthors: new Set(['Asystent']),
  });
  const parts = await JSZip.loadAsync(exported.buffer);
  const app = await parts.file('docProps/app.xml')!.async('string');
  assert.equal(/folio/i.test(app), false, app);
  assert.equal(exported.leakAudit.passed, true);
  assert.equal(exported.folioMarkupRemovedCount, 2);
});
