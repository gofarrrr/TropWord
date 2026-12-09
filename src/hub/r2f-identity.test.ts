/**
 * R2f (item 4): the overlap rule knows a proposal by what the session recorded for it, not by the author label. An
 * insertion signed "Asystent" that this session never recorded as a proposal is not called a proposal.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, ENGINES, fixtureBytes, inspect, openCase } from '../../tests/acceptance/helpers';

async function withForeignAssistantInsertion(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('a1-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const before = '<w:r><w:rPr></w:rPr><w:t>Żetony czekają w kasetce.</w:t></w:r>';
  assert.ok(xml.includes(before));
  const after =
    '<w:r><w:rPr></w:rPr><w:t xml:space="preserve">Żetony czekają w </w:t></w:r>' +
    '<w:ins w:id="901" w:author="Asystent" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr></w:rPr><w:t>kasetce</w:t></w:r></w:ins>' +
    '<w:r><w:rPr></w:rPr><w:t>.</w:t></w:r>';
  zip.file('word/document.xml', xml.replace(before, after));
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  test(`R2f ${engine} (item 4): an unrecorded insertion signed "Asystent" is not called a proposal`, async (t) => {
    const c = await openCase(engine, 'a1-lo', undefined, await withForeignAssistantInsertion());
    t.after(c.cleanup);
    const insertion = (await inspect(c)).trackedChanges.find((change) => change.anchorId === 'p_002' && change.newText === 'kasetce');
    assert.ok(insertion, 'the fixture has the insertion');
    const result = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kasetce', occurrence: 1, newText: 'skrzynce', reason: 'Test.' });
    assert.equal(result.status, 'rejected');
    assert.equal(
      result.reason,
      `nie zastosowano: zakres nachodzi na nierozstrzygnięte wstawienie ${insertion.changeId} podpisane tym samym autorem („Asystent”), którego ta sesja nie zapisała jako propozycji (sprawdzono zakresy wstawień w tekście kotwicy p_002 i uzasadnienia zapisane dla propozycji); najpierw przyjmij albo odrzuć to wstawienie.`,
    );
  });
}
