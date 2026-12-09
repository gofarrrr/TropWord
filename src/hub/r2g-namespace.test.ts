/**
 * R2g (finding 3): a paraId is read only in the w14 namespace (by its URI). An attribute `paraId` in another namespace,
 * even placed first and carrying the other paragraph's id, does not redirect an edit.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, ENGINES, fixtureBytes, inspect, openCase } from '../../tests/acceptance/helpers';

async function twoKotParagraphs(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('a1-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const body =
    '<w:body>' +
    '<w:p ext:paraId="10000B02" w14:paraId="10000A01"><w:r><w:t>Pierwszy kot.</w:t></w:r></w:p>' +
    '<w:p ext:paraId="10000A01" w14:paraId="10000B02"><w:r><w:t>Drugi kot.</w:t></w:r></w:p>' +
    '<w:sectPr/></w:body>';
  const next = xml
    .replace(/<w:body>[\s\S]*<\/w:body>/, body)
    .replace(/<w:document\b([^>]*)>/, (_whole, attrs: string) => {
      let open = attrs.replace(/\smc:Ignorable="[^"]*"/, '');
      if (!/xmlns:w14=/.test(open)) open += ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
      if (!/xmlns:mc=/.test(open)) open += ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
      return `<w:document${open} xmlns:ext="urn:example:lexdocx-test" mc:Ignorable="w14 ext">`;
    });
  zip.file('word/document.xml', next);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  test(`R2g ${engine} (finding 3): a paraId in another namespace does not redirect an edit`, async (t) => {
    const c = await openCase(engine, 'a1-lo', undefined, await twoKotParagraphs());
    t.after(c.cleanup);
    const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kot', occurrence: 1, newText: 'pies', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const anchors = (await inspect(c)).anchors;
    assert.equal(anchors.find((a) => a.anchorId === 'p_001')!.visibleText, 'Pierwszy kot.');
    assert.ok(anchors.find((a) => a.anchorId === 'p_002')!.visibleText.includes('pies'), anchors.map((a) => a.visibleText).join(' | '));
  });
}
