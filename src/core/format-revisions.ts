import JSZip from 'jszip';
import { xmlPartNames } from './xml-parts';
import { decodeXmlBytes } from './xml-text';
import { flattenScoped, isWordElement, scopedAttribute, scopeXml, wordNamespaces } from './xml-scope';

/**
 * R4h D8: tracked changes of formatting (w:rPrChange, w:pPrChange, w:sectPrChange, w:tblPrChange, ...). The editors list the changes of
 * text; these stay in the file until an export decides them, so the journal of a clean export has to name them too.
 */
const formattingChanges = ['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'trPrChange', 'tcPrChange', 'tblGridChange', 'numberingChange'];

export interface FormattingRevision {
  /** A journal id: `fmt:<part>:<element>:<w:id>`. */
  changeId: string;
  author: string;
}

export async function listFormattingRevisions(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<FormattingRevision[]> {
  const zip = await JSZip.loadAsync(bytes);
  const found: FormattingRevision[] = [];
  for (const name of await xmlPartNames(zip)) {
    const xml = decodeXmlBytes(await zip.file(name)!.async('uint8array'), false);
    if (!/PrChange|numberingChange|tblGridChange/.test(xml)) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      const kind = formattingChanges.find((local) => isWordElement(element, local));
      if (!kind) continue;
      found.push({
        changeId: `fmt:${name}:${kind}:${scopedAttribute(element, wordNamespaces, 'id') ?? ''}`,
        author: scopedAttribute(element, wordNamespaces, 'author') ?? '',
      });
    }
  }
  return found;
}
