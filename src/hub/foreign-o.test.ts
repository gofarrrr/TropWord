import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import type { TrackedChangeSummary } from '../core/types';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { testOnOoxml, pinnedEngine } from '../../tests/helpers/engine-pin';

const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"';
const lawyer = 'r.pr. Jan Kowalski';

async function openPackage(body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-o-'));
  const fileName = 'Umowa.docx';
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [name, xml] of Object.entries(extras)) zip.file(name, xml);
  fs.writeFileSync(path.join(dir, fileName), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer, pinnedEngine());
  const opened = await hub.openDocument(fileName);
  const working = path.join(dir, 'Umowa.asystent.docx');
  const readCurrent = () => fs.readFileSync(fs.existsSync(working) ? working : path.join(dir, fileName));
  const partOf = async (bytes: Buffer, name: string) => (await JSZip.loadAsync(bytes)).file(name)?.async('string') ?? '';
  return {
    dir,
    hub,
    opened,
    readCurrent,
    partOf,
    close: () => fs.rmSync(dir, { recursive: true, force: true }),
  };
}

testOnOoxml('O1 a revision or comment with no author counts as another author', async () => {
  const cleanBodies = [
    `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="50"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:pPrChange w:id="51"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Klauzula</w:t></w:r></w:p>`,
    `<w:tbl><w:tblPr><w:tblPrChange w:id="52"><w:tblPr/></w:tblPrChange></w:tblPr>` +
      `<w:tr><w:trPr><w:trPrChange w:id="53"><w:trPr/></w:trPrChange></w:trPr>` +
      `<w:tc><w:tcPr><w:tcPrChange w:id="54"><w:tcPr/></w:tcPrChange></w:tcPr>` +
      `<w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
    `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="5" w16cex:author="Anna Nowak"><w:rPr/></w:rPrChange></w:rPr><w:t>Tekst</w:t></w:r></w:p>`,
  ];
  for (const body of cleanBodies) {
    const doc = await openPackage(body);
    try {
      await assert.rejects(() => doc.hub.exportForClient(doc.opened.docId, 'clean'), /blokuje plik \.final\.docx|Eksport czysty \(\.final\.docx\) jest zablokowany/);
      assert.equal(fs.existsSync(path.join(doc.dir, 'Umowa.final.docx')), false);
    } finally {
      doc.close();
    }
  }

  const hidden = `<w:del w:id="55"><w:r><w:delText>BezAutora</w:delText></w:r></w:del>`;
  const wrapped = `<w:p><w:r><w:t>Wstęp </w:t></w:r><w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Tekst </w:t></w:r>${hidden}</w:ins></w:p>`;
  const accepted = await openPackage(wrapped);
  try {
    const result = await accepted.hub.resolveChange(accepted.opened.docId, 'chg_1', 'accept');
    const xml = await accepted.partOf(accepted.readCurrent(), 'word/document.xml');
    const kept = result.result.status === 'rejected' || xml.includes('BezAutora');
    assert.equal(kept, true, result.result.reason);
    if (result.result.status === 'rejected') assert.match(xml, /BezAutora/);
  } finally {
    accepted.close();
  }

  const beside = await openPackage(
    `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Wstęp </w:t></w:r><w:r><w:rPr><w:b/><w:rPrChange w:id="5"><w:rPr/></w:rPrChange></w:rPr><w:t>klauzula</w:t></w:r></w:p>`,
  );
  try {
    const edited = await beside.hub.executeMcpTool('propose_edit', {
      docId: beside.opened.docId, anchorId: 'p_001', oldText: 'Wstęp', newText: 'Wprowadzenie', reason: 'Korekta',
    }) as { status: string };
    const xml = await beside.partOf(beside.readCurrent(), 'word/document.xml');
    assert.equal(edited.status, 'applied');
    assert.equal((xml.match(/<w:rPrChange\b/g) ?? []).length, 1);
    assert.match(xml, /<w:rPrChange w:id="5"><w:rPr\/><\/w:rPrChange>/);
  } finally {
    beside.close();
  }

  const namespaced = await openPackage(
    `<w:p><w:r><w:t>To jest </w:t></w:r><w:r><w:rPr><w:b/><w:rPrChange w:id="19" w15:author="Anna Nowak" w:date="2026-01-02T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>ważne</w:t></w:r><w:r><w:t> postanowienie.</w:t></w:r></w:p>`,
  );
  try {
    const edited = await namespaced.hub.executeMcpTool('propose_edit', {
      docId: namespaced.opened.docId, anchorId: 'p_001', oldText: 'postanowienie', newText: 'zastrzeżenie', reason: 'Precyzja',
    }) as { status: string; reason?: string };
    const xml = await namespaced.partOf(namespaced.readCurrent(), 'word/document.xml');
    assert.equal(edited.status, 'applied', edited.reason);
    assert.match(xml, /w15:author="Anna Nowak"/);
    assert.match(xml, /<w:rPrChange w:id="19" w15:author="Anna Nowak" w:date="2026-01-02T10:00:00Z"><w:rPr\/><\/w:rPrChange>/);
  } finally {
    namespaced.close();
  }

  const comments = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${ns}><w:comment w:id="7" w:initials="AN" w:date="2026-01-01T11:00:00Z"><w:p><w:r><w:t>Uwaga z inicjałami</w:t></w:r></w:p></w:comment></w:comments>`;
  const marked = `<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>A </w:t></w:r><w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Tekst</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:ins></w:p>`;
  const commentDoc = await openPackage(marked, { 'word/comments.xml': comments });
  try {
    const rejected = await commentDoc.hub.resolveChange(commentDoc.opened.docId, 'chg_1', 'reject');
    const xml = await commentDoc.partOf(commentDoc.readCurrent(), 'word/document.xml');
    const kept = rejected.result.status === 'rejected' || xml.includes('commentRangeEnd');
    assert.equal(kept, true, rejected.result.reason);
    assert.match(xml, /commentRangeEnd/);
    assert.match(await commentDoc.partOf(commentDoc.readCurrent(), 'word/comments.xml'), /Uwaga z inicjałami/);
  } finally {
    commentDoc.close();
  }

  const redline = await openPackage(`<w:p><w:ins w:id="1" w:rsidR="00AA11BB"><w:r w:rsidR="00AA11BB"><w:t>BezAutora</w:t></w:r></w:ins></w:p>`);
  try {
    const out = await redline.hub.exportForClient(redline.opened.docId, 'redline');
    const xml = await redline.partOf(fs.readFileSync(out.outputPath), 'word/document.xml');
    assert.match(xml, /w:rsidR="00AA11BB"/);
  } finally {
    redline.close();
  }
});

test('O2 every XML part under word stays outside another author\'s markup', async () => {
  const anna = 'Anna Nowak';
  const comments = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${ns}><w:comment w:id="7" w:author="${anna}" w:date="2026-01-01T11:00:00Z" w:initials="AN"><w:p><w:r><w:t>Uwaga Anny</w:t></w:r></w:p></w:comment></w:comments>`;
  const footer = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${ns}><w:p><w:r><w:t>Stopka </w:t></w:r><w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"><w:commentRangeStart w:id="7"/><w:r><w:t>Tekst</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:ins></w:p></w:ftr>`;
  const footerDoc = await openPackage('<w:p><w:r><w:t>Treść</w:t></w:r></w:p>', {
    'word/comments.xml': comments,
    'word/footer_custom.xml': footer,
  });
  try {
    const snapshot = await footerDoc.hub.executeMcpTool('inspect_document', { docId: footerDoc.opened.docId }) as {
      trackedChanges: Array<{ changeId: string; partName?: string }>;
    };
    const change = snapshot.trackedChanges.find((item) => item.partName === 'word/footer_custom.xml');
    assert.ok(change);
    await footerDoc.hub.resolveChange(footerDoc.opened.docId, change.changeId, 'reject');
    const xml = await footerDoc.partOf(footerDoc.readCurrent(), 'word/footer_custom.xml');
    assert.match(xml, /commentRangeStart/);
  } finally {
    footerDoc.close();
  }

  const nested = `<w:ins w:id="100" w:author="Asystent" w:date="2026-01-01T10:00:33Z"/>`;
  const parts: Array<[string, string]> = [
    ['word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${ns}><w:style w:type="paragraph" w:styleId="Normal"><w:pPr><w:pPrChange w:id="99" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:pPr><w:rPr>${nested}</w:rPr></w:pPr></w:pPrChange></w:pPr></w:style></w:styles>`],
    ['word/numbering.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${ns}><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:pPr><w:rPr><w:rPrChange w:id="88" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:rPr>${nested.replace('100', '89')}</w:rPr></w:rPrChange></w:rPr></w:pPr></w:lvl></w:abstractNum></w:numbering>`],
    ['word/glossary/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:glossaryDocument ${ns}><w:docParts><w:docPart><w:docPartBody><w:p><w:pPr><w:pPrChange w:id="77" w:author="${anna}"><w:pPr><w:rPr>${nested.replace('100', '78')}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Glosariusz</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`],
  ];
  for (const [name, xml] of parts) {
    const doc = await openPackage('<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>', { [name]: xml });
    try {
      await assert.rejects(() => doc.hub.exportForClient(doc.opened.docId, 'redline'), (error: Error) =>
        error.message.includes(name) && /Asystent.*innego autora/.test(error.message));
      assert.equal(fs.existsSync(path.join(doc.dir, 'Umowa.klient.docx')), false, `${name}: no redline file was created`);
      assert.equal(await doc.partOf(fs.readFileSync(doc.opened.model.originalPath), name), xml);
    } finally {
      doc.close();
    }
  }

  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${ns}><w:style w:type="paragraph" w:styleId="Normal"><w:rPr><w:rPrChange w:id="5" w15:author="${anna}"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr></w:style></w:styles>`;
  const clean = await openPackage('<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>', { 'word/styles.xml': styles });
  try {
    await assert.rejects(() => clean.hub.exportForClient(clean.opened.docId, 'clean'), /Eksport czysty \(\.final\.docx\) jest zablokowany/);
    assert.equal(fs.existsSync(path.join(clean.dir, 'Umowa.final.docx')), false, 'no clean file was created');
    assert.equal(fs.existsSync(path.join(clean.dir, 'Umowa.klient.docx')), false, 'no redline file was created');
  } finally {
    clean.close();
  }
});

test('O3 resolving an outer revision leaves a nested revision byte for byte', async () => {
  const anna = 'Anna Nowak';
  const cases = [
    {
      action: 'accept' as const,
      body:
        `<w:p><w:r><w:t>Wstęp </w:t></w:r>` +
        `<w:ins w:id="1" w:author="${anna}" w:date="2026-01-01T10:00:00Z">` +
        `<w:r><w:t>Tekst </w:t></w:r>` +
        `<w:del w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>SkresloneAnny</w:delText></w:r></w:del>` +
        `</w:ins></w:p>`,
      kept: `<w:del w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>SkresloneAnny</w:delText></w:r></w:del>`,
      removed: '<w:ins w:id="1"',
    },
    {
      action: 'accept' as const,
      body:
        `<w:p><w:r><w:t>Wstęp </w:t></w:r>` +
        `<w:ins w:id="1" w:author="${anna}" w:date="2026-01-01T10:00:00Z">` +
        `<w:r><w:rPr><w:b/><w:rPrChange w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Tekst</w:t></w:r>` +
        `</w:ins></w:p>`,
      kept: `<w:rPrChange w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange>`,
      removed: '<w:ins w:id="1"',
    },
    {
      action: 'reject' as const,
      body:
        `<w:p><w:r><w:t>Wstęp </w:t></w:r>` +
        `<w:del w:id="1" w:author="${anna}" w:date="2026-01-01T10:00:00Z">` +
        `<w:r><w:delText>Tekst </w:delText></w:r>` +
        `<w:ins w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:r><w:t>DodaneAnny</w:t></w:r></w:ins>` +
        `</w:del></w:p>`,
      kept: `<w:ins w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:r><w:t>DodaneAnny</w:t></w:r></w:ins>`,
      removed: '<w:del w:id="1"',
    },
  ];
  for (const item of cases) {
    const doc = await openPackage(item.body);
    try {
      const result = await doc.hub.resolveChange(doc.opened.docId, 'chg_1', item.action);
      const xml = await doc.partOf(doc.readCurrent(), 'word/document.xml');
      assert.equal(result.result.status, 'applied', result.result.reason);
      assert.ok(xml.includes(item.kept), item.kept);
      assert.equal(xml.includes(item.removed), false);
    } finally {
      doc.close();
    }
  }
});

function submitButtonDisabled(html: string): boolean {
  const tag = html.match(/<button\b(?=[^>]*\btype="submit")[^>]*>/)?.[0] ?? '';
  const bare = tag.replace(/"[^"]*"/g, '').replace(/'[^']*'/g, '');
  return /\sdisabled(?:\s*=|\s|>|\/|$)/.test(bare);
}

function cleanButtonDisabled(fileName: string, trackedChanges: TrackedChangeSummary[]): boolean {
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName,
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges,
    initialMode: 'clean',
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('eksport nie powinien ruszyć')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
  return submitButtonDisabled(html);
}

test('P6 the clean-export check does not treat the disabled colour class as a disabled button', () => {
  const classOnly = '<button type="submit" class="inline-flex disabled:opacity-45"><span>Generuj .final.docx</span></button>';
  assert.equal(submitButtonDisabled(classOnly), false);
  const foreign: TrackedChangeSummary = {
    changeId: 'chg-anna',
    anchorId: 'p_001',
    locationLabel: 'p_001',
    kind: 'edit',
    author: 'Anna Nowak',
    date: '2026-01-01T00:00:00Z',
    oldText: '',
    newText: 'Klauzula',
    reason: '',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
  };
  assert.equal(cleanButtonDisabled('Umowa.docx', [foreign]), true);
  assert.equal(cleanButtonDisabled('Umowa.docx', []), false);
});

test('O4 a table or numbering revision blocks the clean export before it starts', async () => {
  const anna = 'Anna Nowak';
  const cells =
    `<w:tbl><w:tr><w:tc><w:tcPr>` +
    `<w:cellIns w:id="65" w:author="${anna}" w:date="2026-01-02T10:00:00Z"/>` +
    `<w:cellDel w:id="66" w:author="${anna}" w:date="2026-01-02T10:00:00Z"/>` +
    `<w:cellMerge w:id="67" w:author="${anna}" w:date="2026-01-02T10:00:00Z"/>` +
    `</w:tcPr><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${ns}><w:num w:numId="1"><w:abstractNumId w:val="0"/><w:numberingChange w:id="70" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:ins w:id="71" w:author="${anna}"/></w:numberingChange></w:num></w:numbering>`;
  const tableDoc = await openPackage(cells, { 'word/numbering.xml': numbering });
  try {
    const blocking = tableDoc.opened.snapshot.trackedChanges.filter((change) => change.resolutionMessage);
    assert.ok(blocking.length >= 4);
    assert.ok(blocking.every((change) => change.resolutionMessage?.includes('blokuje plik .final.docx')));
    assert.ok(blocking.every((change) => !/w:[A-Za-z]/.test(change.resolutionMessage ?? '')));
    assert.equal(cleanButtonDisabled('Umowa.docx', tableDoc.opened.snapshot.trackedChanges), true);
    await assert.rejects(() => tableDoc.hub.exportForClient(tableDoc.opened.docId, 'clean'), /blokuje plik \.final\.docx|Eksport czysty \(\.final\.docx\) jest zablokowany/);
    assert.equal(fs.existsSync(path.join(tableDoc.dir, 'Umowa.final.docx')), false);
  } finally {
    tableDoc.close();
  }

  const nested =
    `<w:p><w:r><w:t>Zostaje </w:t></w:r>` +
    `<w:del w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:ins w:id="2" w:author="${anna}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>CudzeWstawienie</w:delText></w:r></w:ins>` +
    `</w:del></w:p>`;
  const hidden = await openPackage(nested);
  try {
    const foreign = hidden.opened.snapshot.trackedChanges.find((change) => change.author === anna);
    assert.ok(foreign);
    assert.equal(cleanButtonDisabled('Umowa.docx', hidden.opened.snapshot.trackedChanges), true);
  } finally {
    hidden.close();
  }
});

testOnOoxml('O5 an edit beside a namespaced format change applies, and a foreign property change is left untouched', async () => {
  const anna = 'Anna Nowak';
  const run = `<w:r><w:rPr><w:b/><w:rPrChange w:id="19" w15:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>ważne</w:t></w:r>`;
  const beside = await openPackage(`<w:p><w:r><w:t>To jest </w:t></w:r>${run}<w:r><w:t> postanowienie.</w:t></w:r></w:p>`);
  try {
    const edited = await beside.hub.executeMcpTool('propose_edit', {
      docId: beside.opened.docId, anchorId: 'p_001', oldText: 'postanowienie', newText: 'zastrzeżenie', reason: 'Precyzja',
    }) as { status: string; reason?: string };
    const xml = await beside.partOf(beside.readCurrent(), 'word/document.xml');
    assert.equal(edited.status, 'applied', edited.reason);
    assert.ok(xml.includes(run));
  } finally {
    beside.close();
  }

  const mark = `<w:ins w:id="100" w:author="${anna}" w:date="2026-01-01T10:00:33Z"/>`;
  const body = `<w:p><w:pPr><w:pPrChange w:id="99" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:pPr><w:rPr>${mark}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Tekst</w:t></w:r></w:p>`;
  const redline = await openPackage(body);
  try {
    const out = await redline.hub.exportForClient(redline.opened.docId, 'redline');
    const xml = await redline.partOf(fs.readFileSync(out.outputPath), 'word/document.xml');
    assert.ok(xml.includes(mark));
    assert.equal(xml.includes('w:author="r.pr. Jan Kowalski"'), false);
  } finally {
    redline.close();
  }

  // A successful redline export keeps the whole foreign property change, with its rsid and date.
  const foreignChange =
    `<w:pPrChange w:id="99" w:author="${anna}" w:date="2026-01-02T10:00:33Z" w:rsidR="AAAA1111" w:rsidRPr="BBBB2222">` +
    `<w:pPr w:rsidR="CCCC3333"><w:jc w:val="both"/><w:rPr w:rsidRPr="DDDD4444"><w:ins w:id="100" w:author="${anna}" w:date="2026-01-01T10:00:33Z" w:rsidR="EEEE5555"/></w:rPr></w:pPr></w:pPrChange>`;
  const own = `<w:p w:rsidR="FFFF6666"><w:pPr w:rsidR="FFFF7777">${foreignChange}</w:pPr><w:r w:rsidR="FFFF8888"><w:t>Tekst</w:t></w:r></w:p>`;
  const whole = await openPackage(own);
  try {
    const out = await whole.hub.exportForClient(whole.opened.docId, 'redline');
    const xml = await whole.partOf(fs.readFileSync(out.outputPath), 'word/document.xml');
    assert.ok(xml.includes(foreignChange), 'the other author\'s property change is byte for byte, with its rsid and date');
    for (const stripped of ['FFFF6666', 'FFFF7777', 'FFFF8888']) assert.equal(xml.includes(stripped), false, stripped);
  } finally {
    whole.close();
  }
});

testOnOoxml('O6 a refused save keeps the paragraph anchors from the last checkpoint', async () => {
  const body =
    `<w:p><w:r><w:t>Akapit bezpieczny.</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>Wstęp </w:t></w:r><w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Tekst </w:t></w:r>` +
    `<w:del w:id="2" w:author="Anna Nowak" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>Cudze</w:delText></w:r></w:del></w:ins></w:p>`;
  const doc = await openPackage(body);
  try {
    const edited = await doc.hub.executeMcpTool('propose_edit', {
      docId: doc.opened.docId, anchorId: 'p_001', oldText: 'bezpieczny', newText: 'zmieniony', reason: 'Test',
    }) as { status: string };
    const inserted = await doc.hub.executeMcpTool('propose_insert_paragraph', {
      docId: doc.opened.docId, afterAnchorId: 'p_001', text: 'Wstawiony akapit', reason: 'Test',
    }) as { status: string };
    assert.equal(edited.status, 'applied');
    assert.equal(inserted.status, 'applied');
    const anchorsBefore = doc.opened.model.blocks.map((block) => block.kind === 'paragraph' ? block.anchorId : block.tableId);
    const target = doc.opened.model.blocks.find((block) => block.kind === 'paragraph' && block.anchorId === 'p_002');
    assert.ok(target && target.kind === 'paragraph');
    target.segments = [{ id: 'x', type: 'text', text: 'Wstęp Tekst' }];
    target.dirty = true;
    doc.opened.model.dirtyAnchors = ['p_002'];
    const saved = await doc.hub.executeMcpTool('save_working_copy', { docId: doc.opened.docId }) as { status?: string };
    const anchorsAfter = doc.opened.model.blocks.map((block) => block.kind === 'paragraph' ? block.anchorId : block.tableId);
    assert.equal(saved.status, 'rejected');
    assert.deepEqual(anchorsAfter, anchorsBefore);
  } finally {
    doc.close();
  }
});

test('O7 export refuses a name that already belongs to another author', async () => {
  const body =
    `<w:p><w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Moje </w:t></w:r></w:ins>` +
    `<w:ins w:id="2" w:author="Anna Nowak" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Anny</w:t></w:r></w:ins></w:p>`;
  const doc = await openPackage(body);
  try {
    for (const name of ['Anna Nowak', 'anna nowak', 'ANNA  NOWAK', 'Anna\u00A0Nowak']) {
      await assert.rejects(() => doc.hub.exportForClient(doc.opened.docId, 'redline', name), /nazwisk/);
      assert.equal(fs.existsSync(path.join(doc.dir, 'Umowa.klient.docx')), false, name);
    }
    const out = await doc.hub.exportForClient(doc.opened.docId, 'redline', 'Ewa Lis');
    const xml = await doc.partOf(fs.readFileSync(out.outputPath), 'word/document.xml');
    assert.equal((xml.match(/w:author="Anna Nowak"/g) ?? []).length, 1);
    assert.match(xml, /w:author="Ewa Lis"/);
  } finally {
    doc.close();
  }
});

test('O8 a non-breaking space stays in the creator and single-quoted people names are rewritten', async () => {
  const core =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    '<dc:creator>Asystent\u00A0</dc:creator><cp:lastModifiedBy> Asystent </cp:lastModifiedBy></cp:coreProperties>';
  const people =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
    '<w15:person w15:author=\'Asystent\'><w15:presenceInfo w15:providerId=\'None\' w15:userId=\'Asystent\'/></w15:person></w15:people>';
  const doc = await openPackage('<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>', {
    'docProps/core.xml': core,
    'word/people.xml': people,
  });
  try {
    // R4b: without the assistant comments the person record of the assistant is dropped; with them it is rewritten to the lawyer.
    const out = await doc.hub.exportForClient(doc.opened.docId, 'redline', undefined, { assistantComments: 'include' });
    const bytes = fs.readFileSync(out.outputPath);
    const outCore = await doc.partOf(bytes, 'docProps/core.xml');
    const outPeople = await doc.partOf(bytes, 'word/people.xml');
    assert.match(outCore, /<dc:creator>Asystent\u00A0<\/dc:creator>/);
    assert.match(outCore, /<cp:lastModifiedBy>r\.pr\. Jan Kowalski<\/cp:lastModifiedBy>/);
    assert.equal(outPeople.includes('Asystent'), false);
    assert.match(outPeople, /w15:author='r\.pr\. Jan Kowalski'/);
    assert.match(outPeople, /w15:userId='r\.pr\. Jan Kowalski'/);
  } finally {
    doc.close();
  }
});

test('O10 resolving a revision with no author leaves that revision in place', async () => {
  const body = `<w:p><w:ins w:id="28"><w:r><w:t>BezAutoraWst </w:t></w:r></w:ins><w:r><w:t>Koniec</w:t></w:r></w:p>`;
  const kept = '<w:ins w:id="28"><w:r><w:t>BezAutoraWst </w:t></w:r></w:ins>';
  for (const action of ['accept', 'reject'] as const) {
    const doc = await openPackage(body);
    try {
      const result = await doc.hub.resolveChange(doc.opened.docId, 'chg_28', action);
      const xml = await doc.partOf(doc.readCurrent(), 'word/document.xml');
      assert.equal(result.result.status, 'rejected', action);
      assert.ok(xml.includes(kept), action);
    } finally {
      doc.close();
    }
  }
});
