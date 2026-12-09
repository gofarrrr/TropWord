/**
 * R4b-3 (Sol): word/people.xml nie zdradza Asystenta. Rekord osoby Asystenta ma wlasne userId (np. S::asystent@...::guid)
 * i providerId. Gdy komentarze Asystenta sa wylaczone z wersji dla drugiej strony albo plik jest czysty, rekord nie ma
 * zastosowania i jest usuwany; gdy komentarze zostaja (pod nazwiskiem prawnika), userId i providerId nie wskazuja Asystenta.
 * Rekord innego autora zostaje bez zmian.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, openCase } from './helpers';

const NAME = 'mec. Anna Nowak';
const ASSISTANT_USER = 'S::asystent@kancelaria.example::0f0f0f0f-0000-4000-8000-00000000a551';
const OTHER_USER = 'S::anna.kowalska@kancelaria.example::0f0f0f0f-0000-4000-8000-00000000b002';
const PEOPLE = '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
  `<w15:person w15:author="Asystent"><w15:presenceInfo w15:providerId="AD" w15:userId="${ASSISTANT_USER}"/></w15:person>` +
  `<w15:person w15:author="Anna Kowalska"><w15:presenceInfo w15:providerId="AD" w15:userId="${OTHER_USER}"/></w15:person>` +
  '</w15:people>';

async function withPeople(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  zip.file('word/people.xml', PEOPLE);
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/></Types>'));
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rIdPeople1" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/></Relationships>'));
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

async function assistantComment(engine: (typeof ENGINES)[number]) {
  const c = await openCase(engine, 'umowa-lo', LAWYER, await withPeople());
  const { anchors } = await inspect(c);
  const answer = await call(c, 'propose_comment', {
    anchorId: anchors[1].anchorId, quote: anchors[1].visibleText.slice(0, 6), body: 'Strategia: ustąpić przy 15%.', category: 'risk',
  });
  assert.equal(answer.status, 'applied', answer.reason);
  return c;
}

async function exported(path: string): Promise<{ people: string | undefined; all: string }> {
  const zip = await JSZip.loadAsync(fs.readFileSync(path));
  const texts: string[] = [];
  for (const entry of Object.values(zip.files)) if (!entry.dir) texts.push(await entry.async('string'));
  return { people: await zip.file('word/people.xml')?.async('string'), all: texts.join('\n') };
}

for (const engine of ENGINES) {
  test(`[${engine}] R4b the redline without the assistant comments carries no person record of the assistant, and the record of another author stays`, async (t) => {
    const c = await assistantComment(engine);
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const { people, all } = await exported(out.outputPath);
    assert.doesNotMatch(all, /asystent@kancelaria|0f0f0f0f-0000-4000-8000-00000000a551/i, 'no user ID of the assistant in any part');
    assert.match(people ?? '', new RegExp(OTHER_USER.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')), 'the person of another author stays');
  });

  test(`[${engine}] R4b the clean export carries no person record of the assistant either`, async (t) => {
    const c = await assistantComment(engine);
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'clean', NAME);
    const { people, all } = await exported(out.outputPath);
    assert.doesNotMatch(all, /asystent@kancelaria|0f0f0f0f-0000-4000-8000-00000000a551/i);
    assert.match(people ?? '', new RegExp(OTHER_USER.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  });

  test(`[${engine}] R4b with the assistant comments included the person of the assistant is the lawyer, with no user ID or provider of the assistant`, async (t) => {
    const c = await assistantComment(engine);
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    const { people, all } = await exported(out.outputPath);
    assert.doesNotMatch(all, /asystent@kancelaria|0f0f0f0f-0000-4000-8000-00000000a551/i);
    assert.match(people ?? '', new RegExp(`<w15:person w15:author="${NAME}"><w15:presenceInfo w15:providerId="None" w15:userId="${NAME}"/></w15:person>`));
    assert.match(people ?? '', new RegExp(OTHER_USER.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  });
}
