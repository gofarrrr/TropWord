/**
 * R4h B: przebieg z ukrytym formatowaniem jest ukryty jako calosc. Liczy sie kazdy element z trescia: w:t, w:delText,
 * w:instrText, w:delInstrText, w:sym, tekst rownania (m:t) i w:fldSimple@w:instr. Zdanie dla prawnika mowi dokladnie, co sprawdzono.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, fixtureBytes, loadParts, openCase } from './helpers';

const NAME = 'mec. Anna Nowak';
const V = '<w:rPr><w:vanish/></w:rPr>';

const CASES: Record<string, string> = {
  'instrText in a complete field': `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r>${V}<w:instrText xml:space="preserve"> TAJNE-INSTR </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>wynik</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`,
  'delInstrText in a deleted field': `<w:del w:id="950" w:author="Asystent" w:date="2026-01-01T00:00:00Z"><w:r>${V}<w:delInstrText> TAJNE-DELINSTR </w:delInstrText></w:r></w:del>`,
  'a hidden symbol': `<w:r>${V}<w:sym w:font="Wingdings" w:char="F0A7"/></w:r>`,
  'a simple field whose runs are hidden': `<w:fldSimple w:instr=" TAJNE-SIMPLE "><w:r>${V}<w:t>x</w:t></w:r></w:fldSimple>`,
  'a hidden deleted text': `<w:del w:id="951" w:author="Asystent" w:date="2026-01-01T00:00:00Z"><w:r>${V}<w:delText>TAJNE-DELTEXT</w:delText></w:r></w:del>`,
  'hidden equation text': `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><w:rPr><w:vanish/></w:rPr><m:t>TAJNE-MATH</m:t></m:r></m:oMath>`,
};

async function withInjected(xml: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const document = await zip.file('word/document.xml')!.async('string');
  const next = document.replace('</w:p>', `${xml}</w:p>`);
  assert.notEqual(next, document);
  zip.file('word/document.xml', next);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

interface Info { places: number; message: string; fingerprint: string }

for (const engine of ENGINES) {
  for (const [label, xml] of Object.entries(CASES)) {
    test(`[${engine}] R4h B ${label} is hidden text: blocks both exports, and the removal takes it out of the file`, async (t) => {
      const c = await openCase(engine, 'umowa-lo', undefined, await withInjected(xml));
      t.after(c.cleanup);
      const lists = await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { hiddenText?: Info; clientExportBlockers: string[]; cleanExportBlockers: string[] };
      assert.ok(lists.hiddenText, 'found as hidden text');
      for (const list of [lists.clientExportBlockers, lists.cleanExportBlockers]) assert.ok(list.some((entry) => /tekst ukryty/.test(entry)), JSON.stringify(list));
      for (const mode of ['redline', 'clean'] as const) await assert.rejects(() => c.hub.exportForClient(c.docId, mode, NAME), /Dokument zawiera tekst ukryty/);
      for (const mode of ['redline', 'clean'] as const) {
        const out = await c.hub.exportForClient(c.docId, mode, NAME, { hiddenText: { action: 'remove', fingerprint: lists.hiddenText.fingerprint } });
        const parts = await loadParts(fs.readFileSync(out.outputPath));
        for (const [name, bytes] of parts) assert.equal(Buffer.from(bytes).toString('utf8').includes('TAJNE-'), false, `${mode}: no secret in ${name}`);
      }
    });
  }

  test(`[${engine}] R4h B the sentence says exactly which kinds of text were checked`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withInjected(CASES['instrText in a complete field']));
    t.after(c.cleanup);
    const lists = await c.hub.executeMcpTool('inspect_document', { docId: c.docId }) as { hiddenText?: Info };
    const message = lists.hiddenText!.message;
    for (const part of ['tekst (w:t)', 'tekst usunięty (w:delText)', 'kody pól (w:instrText, w:delInstrText, w:fldSimple)', 'symbole (w:sym)', 'tekst równań (m:t)', 'nie w stylach']) {
      assert.ok(message.includes(part), `"${part}" in "${message}"`);
    }
  });
}
