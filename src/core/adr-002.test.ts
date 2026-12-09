import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

test('H3 ADR-002 records the rsid exception for other authors as an accepted deviation', () => {
  const adr = fs.readFileSync(new URL('../../docs/ADR-002-rsid.md', import.meta.url), 'utf8');
  assert.match(adr, /Status:\*\* przyjęta 2026-12-01 przez właściciela/);
  assert.match(adr, /w:rsid\* i <w:rsids> usunięte wszędzie/);
  assert.match(adr, /świadome odchylenie/);
  assert.match(
    adr,
    /Atrybuty `w:rsid\*` oraz element `<w:rsids>` są usuwane we wszystkich częściach eksportowanego pliku, poza wnętrzem elementów `w:ins`, `w:del`, `w:moveFrom`, `w:moveTo` i `w:comment` innych autorów oraz poza znacznikami `w:moveFromRangeStart`, `w:moveFromRangeEnd`, `w:moveToRangeStart` i `w:moveToRangeEnd` innych autorów\. Te elementy zostają identyczne bajt w bajt\./
  );
  assert.match(adr, /Zmiany innych autorów muszą zostać zapisane bajt w bajt\./);
  assert.match(adr, /każdy element z autorem innym niż Asystent, razem z całym jego wnętrzem/);
  assert.match(adr, /w:rPrChange/);
  assert.match(adr, /w:pPrChange/);
  assert.match(adr, /w:customXmlInsRangeStart/);
  assert.match(adr, /w:customXmlDelRangeStart/);
  assert.match(adr, /w:customXmlMoveFromRangeStart/);
  assert.match(adr, /w:customXmlMoveToRangeStart/);
  assert.match(adr, /Wartości rsid innych autorów pozostają w pliku\. Nie ujawniają niczego o sesjach LexDocx\./);
  for (const name of [
    'F8 editing and exporting preserve foreign revision and comment bytes and allocate ids above package maximum',
    'G2 preserves foreign moves and their range markers when editing adjacent text',
    'full-package export scrubs people.xml, commentsExtended, app.xml, customXml, w:rsid*, rounds ONLY Asystent w:date to minute, and passes universal ZIP leak audit',
  ]) {
    assert.ok(adr.includes(name), name);
  }
  assert.match(adr, /ten eksport zawiera rewizję innego autora, ale ta rewizja nie ma atrybutów rsid/);
  assert.doesNotMatch(adr, /ten eksport nie zawiera cudzej rewizji/);
});
