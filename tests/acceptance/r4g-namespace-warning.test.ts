/**
 * R4g D10: pakiet z nietypowymi prefiksami przestrzeni nazw jest zglaszany przy otwarciu (dodatkowe pole `namespaceWarning` w
 * odpowiedzi open_document i w snapshocie okna), tym samym zdaniem, ktorym eksport odmawia. Odmowa eksportu zostaje.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { ENGINES, fixtureBytes, openCase } from './helpers';

const DC = 'http://purl.org/dc/elements/1.1/';
const NAME = 'mec. Anna Nowak';

async function withUnusualPrefix(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const xml = await zip.file('docProps/core.xml')!.async('string');
  const next = xml.replace(/<dc:creator>[^<]*<\/dc:creator>/, `<x:creator xmlns:x="${DC}">Autor</x:creator>`);
  assert.notEqual(next, xml);
  zip.file('docProps/core.xml', next);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  test(`[${engine}] R4g D10 open_document and the snapshot carry the sentence the export refuses with`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withUnusualPrefix());
    t.after(c.cleanup);
    const opened = await c.hub.executeMcpTool('open_document', { filePath: c.fileName }) as { namespaceWarning?: string; docId: string };
    assert.ok(opened.namespaceWarning, 'a warning at opening');
    assert.match(opened.namespaceWarning, /docProps\/core\.xml przestrzeń nazw „http:\/\/purl\.org\/dc\/elements\/1\.1\/” jest przypisana do prefiksu „x” zamiast „dc”/);
    let refusal = '';
    try {
      await c.hub.exportForClient(opened.docId, 'redline', NAME);
    } catch (error) {
      refusal = (error as Error).message;
    }
    assert.equal(opened.namespaceWarning, refusal, 'the same sentence as the export refusal (the refusal stays)');
    const inspected = await c.hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { clientExportBlockers: string[] };
    assert.ok(inspected.clientExportBlockers.includes(refusal), 'and the list of blockers keeps it');
    const direct = await c.hub.openDocument(c.fileName, 'review');
    assert.equal(direct.snapshot.namespaceWarning, refusal, 'the window gets the same sentence in the snapshot');
  });

  test(`[${engine}] R4g D10 an ordinary package has no warning field`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const opened = await c.hub.executeMcpTool('open_document', { filePath: c.fileName }) as Record<string, unknown>;
    assert.equal('namespaceWarning' in opened, false);
  });
}
