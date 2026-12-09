import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { testOnOoxml, pinnedEngine } from '../../tests/helpers/engine-pin';

const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const author = 'Anna Nowak';
const lawyer = 'r.pr. Jan Kowalski';
const foreignRun =
  `<w:r><w:rPr><w:b/><w:rPrChange w:id="5" w:author="${author}" w:date="2026-01-01T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>klauzula</w:t></w:r>`;
const foreignRunFirst =
  `<w:r><w:rPr><w:b/><w:rPrChange w:id="5" w:author="${author}" w:date="2026-01-01T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Wstęp </w:t></w:r>`;

async function open(body: string) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-n3-'));
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer, pinnedEngine());
  const opened = await hub.openDocument('Umowa.docx');
  const bytes = () => {
    const working = path.join(dir, 'Umowa.asystent.docx');
    return fs.readFileSync(fs.existsSync(working) ? working : path.join(dir, 'Umowa.docx'));
  };
  return {
    hub,
    opened,
    bytes,
    cleanup: () => fs.rmSync(dir, { recursive: true, force: true }),
    xml: async () => (await JSZip.loadAsync(bytes())).file('word/document.xml')!.async('string'),
  };
}

testOnOoxml('N3 an edit beside a foreign format change keeps that run and a marked paragraph is not merged', async () => {
  const beside = await open(
    `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Wstęp </w:t></w:r>${foreignRun}</w:p>`,
  );
  try {
    const edited = await beside.hub.executeMcpTool('propose_edit', {
      docId: beside.opened.docId, anchorId: 'p_001', oldText: 'Wstęp', newText: 'Wprowadzenie', reason: 'Korekta',
    }) as { status: string };
    assert.equal(edited.status, 'applied');
    const xml = await beside.xml();
    assert.equal((xml.match(/<w:rPrChange\b/g) ?? []).length, 1);
    assert.ok(xml.includes(foreignRun));
    const before = beside.bytes();
    const inside = await beside.hub.executeMcpTool('propose_edit', {
      docId: beside.opened.docId, anchorId: 'p_001', oldText: 'klauzula', newText: 'zapis', reason: 'Korekta',
    }) as { status: string; reason?: string };
    assert.equal(inside.status, 'rejected');
    assert.match(inside.reason ?? '', /nie zastosowano/);
    assert.ok(before.equals(beside.bytes()));
  } finally {
    beside.cleanup();
  }

  const other = await open(`<w:p>${foreignRunFirst}<w:r><w:t>klauzula</w:t></w:r></w:p>`);
  try {
    const edited = await other.hub.executeMcpTool('propose_edit', {
      docId: other.opened.docId, anchorId: 'p_001', oldText: 'klauzula', newText: 'postanowienie', reason: 'Korekta',
    }) as { status: string };
    assert.equal(edited.status, 'applied');
    const xml = await other.xml();
    assert.equal((xml.match(/<w:rPrChange\b/g) ?? []).length, 1);
    assert.ok(xml.includes(foreignRunFirst));
  } finally {
    other.cleanup();
  }

  const marked = `<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Akapit 1</w:t></w:r></w:p>`;
  const cases = [
    `<w:p><w:pPr><w:pPrChange w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Akapit 2</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>Akapit 2</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:rPr><w:ins w:id="3" w:author="${author}" w:date="2026-01-01T11:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Akapit 2</w:t></w:r></w:p>`,
  ];
  for (const following of cases) {
    const doc = await open(marked + following);
    try {
      const before = doc.bytes();
      const snapshot = (await doc.hub.executeMcpTool('inspect_document', { docId: doc.opened.docId })) as {
        trackedChanges: Array<{ changeId: string; author: string }>;
      };
      const change = snapshot.trackedChanges.find((item) => item.author === 'Asystent');
      assert.ok(change);
      const result = await doc.hub.resolveChange(doc.opened.docId, change.changeId, 'accept');
      assert.equal(result.result.status, 'rejected');
      assert.ok(before.equals(doc.bytes()));
    } finally {
      doc.cleanup();
    }
  }
});
