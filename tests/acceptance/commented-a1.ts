/**
 * R2f: a1-lo with one synthetic foreign comment (Recenzent Testowy) on "czekają w" in p_002.
 */
import JSZip from 'jszip';
import { fixtureBytes } from './helpers';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export async function a1WithForeignComment(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('a1-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const before = '<w:r><w:rPr></w:rPr><w:t>Żetony czekają w kasetce.</w:t></w:r>';
  if (!xml.includes(before)) throw new Error('a1-lo changed: p_002 run not found');
  const after =
    '<w:r><w:rPr></w:rPr><w:t xml:space="preserve">Żetony </w:t></w:r><w:commentRangeStart w:id="0"/>' +
    '<w:r><w:rPr></w:rPr><w:t>czekają w</w:t></w:r><w:commentRangeEnd w:id="0"/>' +
    '<w:r><w:rPr></w:rPr><w:commentReference w:id="0"/></w:r>' +
    '<w:r><w:rPr></w:rPr><w:t xml:space="preserve"> kasetce.</w:t></w:r>';
  zip.file('word/document.xml', xml.replace(before, after));
  zip.file(
    'word/comments.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="Recenzent Testowy" w:date="2026-11-21T09:00:00Z" w:initials="RT"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>Czy na pewno?</w:t></w:r></w:p></w:comment></w:comments>`,
  );
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file(
    'word/_rels/document.xml.rels',
    rels.replace('</Relationships>', '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'),
  );
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file(
    '[Content_Types].xml',
    types.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>'),
  );
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}
