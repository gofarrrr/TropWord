/**
 * R2d (B5, B3): anchors are paired with folio paragraphs by w14:paraId, so a paragraph that reads as empty (only a
 * break) keeps its anchor; insertion after a table never lands inside a content control that follows it.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { call, ENGINES, fixtureBytes, inspect, LAWYER, openCase, reopenCase } from '../../tests/acceptance/helpers';

async function umowa(edit: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const next = edit(xml);
  assert.notEqual(next, xml, 'the synthetic change applied');
  zip.file('word/document.xml', next);
  return zip.generateAsync({ type: 'nodebuffer' });
}

for (const engine of ENGINES) {
  test(`R2d ${engine} (B5): insertion after a break-only paragraph lands after it`, async (t) => {
    const bytes = await umowa((xml) => xml.replace(/<w:body>/, '<w:body><w:p><w:r><w:br/></w:r></w:p><w:p/>'));
    const c = await openCase(engine, 'br-pusty', LAWYER, bytes);
    t.after(c.cleanup);
    const answer = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_001', text: 'Nowy akapit.', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const after = (await inspect(c)).anchors.map((a) => a.visibleText);
    assert.equal(after[1], 'Nowy akapit.', JSON.stringify(after.slice(0, 4)));
    assert.equal(after[3], 'UMOWA O ŚWIADCZENIE USŁUG');
    assert.deepEqual((await inspect(await reopenCase(c))).anchors.map((a) => a.visibleText).slice(0, 4), after.slice(0, 4));
  });

  test(`R2d ${engine} (B3): insertion after a table followed by a content control does not go inside it`, async (t) => {
    // The paragraph right after tbl_0 wrapped in a block-level w:sdt.
    const bytes = await umowa((xml) => xml.replace(/(<\/w:tbl>)(<w:p\b[\s\S]*?<\/w:p>)/, '$1<w:sdt><w:sdtPr><w:alias w:val="Pole"/></w:sdtPr><w:sdtContent>$2</w:sdtContent></w:sdt>'));
    const c = await openCase(engine, 'sdt-po-tabeli', LAWYER, bytes);
    t.after(c.cleanup);
    await c.hub.saveWorkingCopy(c.docId);
    const answer = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'tbl_0', text: 'Po tabeli.', reason: 'Test.' });
    const xml = await (await JSZip.loadAsync(fs.readFileSync(c.workingPath))).file('word/document.xml')!.async('string');
    if (answer.status === 'applied') {
      const at = xml.indexOf('Po tabeli.');
      const sdt = xml.indexOf('<w:sdtContent>');
      const sdtEnd = xml.indexOf('</w:sdtContent>');
      assert.ok(at > 0 && !(at > sdt && at < sdtEnd), 'the new paragraph is not inside the content control');
    } else {
      assert.equal(answer.reason, 'nie zastosowano: bezpośrednio po tabeli tbl_0 nie stoi zwykły akapit treści głównej (sprawdzono element po tabeli w word/document.xml), a silnik folio wstawia nowy akapit tylko przed albo po akapicie; dokument się nie zmienił.');
      assert.equal(xml.includes('Po tabeli.'), false);
    }
  });
}
