import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { paragraphContainerViolations } from '../core/ooxml-structure';
import { decodeXmlBytes } from '../core/xml-text';

export async function assertWellFormedDocxXml(buffer: Uint8Array, baseline?: Uint8Array): Promise<void> {
  const zip = await JSZip.loadAsync(buffer);
  const base = baseline ? await JSZip.loadAsync(baseline).catch(() => undefined) : undefined;
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/\.(xml|rels)$/i.test(entry.name)) continue;
    let xml: string;
    try {
      xml = decodeXmlBytes(await entry.async('uint8array'));
      new SaxesParser({ xmlns: true }).write(xml).close();
    } catch (error) {
      throw new Error(`Część ${entry.name} zawiera niepoprawny składniowo XML.`, { cause: error });
    }
    const previous = base?.file(entry.name);
    const previousXml = previous ? decodeXmlBytes(await previous.async('uint8array')) : undefined;
    if (previousXml !== undefined && previousXml === xml) continue;
    const violations = paragraphContainerViolations(xml);
    const alreadyPresent = new Map<string, number>();
    for (const item of previousXml ? paragraphContainerViolations(previousXml) : []) {
      alreadyPresent.set(item, (alreadyPresent.get(item) ?? 0) + 1);
    }
    const introduced = violations.filter((item) => {
      const count = alreadyPresent.get(item) ?? 0;
      if (count > 0) {
        alreadyPresent.set(item, count - 1);
        return false;
      }
      return true;
    });
    if (introduced.length) throw new Error(`Część ${entry.name}: ${introduced[0]}`);
  }
}
