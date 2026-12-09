/**
 * R4f (Sol): dwa problemy zwyklych dokumentow.
 *  1. Eksport z Google Docs jest zablokowany przez kontrole przestrzeni nazw: Google pisze `ap:` dla wlasciwosci
 *     rozszerzonych, przestrzen wlasciwosci podstawowych jako domyslna i `wp14`. Pytanie kontroli nie brzmi "jakie
 *     prefiksy sa zadeklarowane", tylko "czy element lub atrybut, ktory eksport czyta po prefiksie, jest zapisany pod
 *     innym prefiksem". Nieuzywane deklaracje i przestrzenie, ktorych eksport po prefiksie nie czyta, nie blokuja.
 *  2. Redakcja traci sekundy w znacznikach czasu komentarzy CZLOWIEKA w commentsExtensible.xml; zaokraglane maja byc tylko
 *     wpisy Asystenta (durableId -> commentsIds paraId -> komentarz).
 * Dane syntetyczne: pakiet sklejony z fikstury i naglowkow pisanych recznie, tak jak pisze je Google Docs.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, occurrenceOf, openCase, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

/** A package with the headers Google Docs writes: `ap:` properties, the core-properties namespace as the default one, wp14. */
async function googleDocsPackage(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const root = (tag: string, extra = '') => `<w:${tag} xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    `xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:w14="${W14}" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ` +
    `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" mc:Ignorable="w14 w15 wp14"${extra}>`;
  for (const [part, tag] of [['word/document.xml', 'document'], ['word/styles.xml', 'styles'], ['word/numbering.xml', 'numbering']] as const) {
    const xml = await zip.file(part)!.async('string');
    const next = xml.replace(new RegExp(`<w:${tag}\\b[^>]*>`), root(tag));
    assert.notEqual(next, xml, part);
    zip.file(part, next);
  }
  zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
    'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:creator>Jan Kowalski</dc:creator><lastModifiedBy>Asystent</lastModifiedBy>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T10:00:00Z</dcterms:created></coreProperties>');
  zip.file('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<ap:Properties xmlns:ap="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<ap:Application>Google Docs</ap:Application><ap:Pages>1</ap:Pages></ap:Properties>');
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

async function edited(c: Case): Promise<void> {
  const { anchors } = await inspect(c);
  const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
  const answer = await call(c, 'propose_edit', {
    anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf('Strony'), 6),
    newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
  });
  assert.equal(answer.status, 'applied', answer.reason);
}

for (const engine of ENGINES) {
  test(`[${engine}] R4f a Google Docs package (ap:, default core-properties namespace, wp14) exports in both modes`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', LAWYER, await googleDocsPackage());
    t.after(c.cleanup);
    await edited(c);
    for (const mode of ['redline', 'clean'] as const) {
      const out = await c.hub.exportForClient(c.docId, mode, NAME);
      const zip = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
      const core = await zip.file('docProps/core.xml')!.async('string');
      assert.doesNotMatch(core, /Asystent/, `${mode}: the assistant is not the last editor of the file`);
      assert.match(core, /<lastModifiedBy>mec\. Anna Nowak<\/lastModifiedBy>/, `${mode}: the default-namespace lastModifiedBy is the lawyer`);
      assert.match(await zip.file('docProps/app.xml')!.async('string'), /<ap:Application>Google Docs<\/ap:Application>/, mode);
      assert.equal(out.leakAudit.passed, true, mode);
    }
  });

  test(`[${engine}] R4f the redline rounds only the assistant's timestamps in commentsExtensible, the human ones keep their seconds`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
    const CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
    const CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
    zip.file('word/comments.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W}" xmlns:w14="${W14}">` +
      '<w:comment w:id="0" w:author="Anna Kowalska" w:date="2026-01-01T09:10:43Z" w:initials="AK"><w:p w14:paraId="0A0A0A01"><w:r><w:t>Uwaga człowieka</w:t></w:r></w:p></w:comment>' +
      '<w:comment w:id="1" w:author="Asystent" w:date="2026-01-01T09:11:17Z" w:initials="AS"><w:p w14:paraId="0A0A0A02"><w:r><w:t>Uwaga Asystenta</w:t></w:r></w:p></w:comment></w:comments>');
    zip.file('word/commentsIds.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cid:commentsIds xmlns:w16cid="${CID}">` +
      '<w16cid:commentId w16cid:paraId="0A0A0A01" w16cid:durableId="1B1B1B01"/><w16cid:commentId w16cid:paraId="0A0A0A02" w16cid:durableId="1B1B1B02"/></w16cid:commentsIds>');
    zip.file('word/commentsExtensible.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cex:commentsExtensible xmlns:w16cex="${CEX}">` +
      '<w16cex:commentExtensible w16cex:durableId="1B1B1B01" w16cex:dateUtc="2026-01-01T09:10:43Z"/><w16cex:commentExtensible w16cex:durableId="1B1B1B02" w16cex:dateUtc="2026-01-01T09:11:17Z"/></w16cex:commentsExtensible>');
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>',
      '<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' +
      '<Relationship Id="rIdC2" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>' +
      '<Relationship Id="rIdC3" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/></Relationships>'));
    const types = await zip.file('[Content_Types].xml')!.async('string');
    const wm = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
    zip.file('[Content_Types].xml', types.replace('</Types>',
      `<Override PartName="/word/comments.xml" ContentType="${wm}comments+xml"/><Override PartName="/word/commentsIds.xml" ContentType="${wm}commentsIds+xml"/>` +
      `<Override PartName="/word/commentsExtensible.xml" ContentType="${wm}commentsExtensible+xml"/></Types>`));
    const document = await zip.file('word/document.xml')!.async('string');
    zip.file('word/document.xml', document.replace(/(<w:p\b[^>]*>)((?:(?!<\/w:p>)[^])*?<w:r>)/,
      '$1<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/>$2').replace(/<\/w:p>/,
      '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>'));
    const c = await openCase(engine, 'umowa-lo', LAWYER, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    const result = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
    const extensible = await result.file('word/commentsExtensible.xml')!.async('string');
    const human = /durableId="1B1B1B01"[^>]*dateUtc="([^"]*)"|dateUtc="([^"]*)"[^>]*durableId="1B1B1B01"/.exec(extensible);
    const assistant = /durableId="1B1B1B02"[^>]*dateUtc="([^"]*)"|dateUtc="([^"]*)"[^>]*durableId="1B1B1B02"/.exec(extensible);
    assert.equal(human?.[1] ?? human?.[2], '2026-01-01T09:10:43Z', 'the timestamp of the human comment keeps its seconds');
    assert.match(assistant?.[1] ?? assistant?.[2] ?? '', /:00Z$/, 'the timestamp of the assistant comment is rounded to the minute');
    assert.match(await result.file('word/comments.xml')!.async('string'), /w:date="2026-01-01T09:10:43Z"/, 'the human comment date in comments.xml is untouched');
  });
}
