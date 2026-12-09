/**
 * R6 B3: Ensures built-in paragraph heading styles (`Heading1`, `Heading2`, `Heading3`) exist and
 * are visible in `word/styles.xml` when serving a working copy to the editing window, without
 * duplicating localized template styles (e.g. Polish `Nagwek1` / German `berschrift1` whose
 * `w:name` is `heading 1`) and without mutating any foreign revision elements.
 *
 * Deterministic: identical input bytes always produce identical output bytes (and when all three
 * heading levels are already defined and visible, the exact input Uint8Array is returned unchanged).
 */
import path from 'node:path';
import JSZip from 'jszip';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const STYLES_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const STYLES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';

export type HeadingLevel = 1 | 2 | 3;

interface HeadingSpec {
  level: HeadingLevel;
  defaultId: string;
  builtInName: string;
  outlineLvl: number;
  beforeTwips: number;
  afterTwips: number;
  halfPoints: number;
}

const HEADING_SPECS: readonly HeadingSpec[] = [
  { level: 1, defaultId: 'Heading1', builtInName: 'heading 1', outlineLvl: 0, beforeTwips: 240, afterTwips: 80, halfPoints: 32 },
  { level: 2, defaultId: 'Heading2', builtInName: 'heading 2', outlineLvl: 1, beforeTwips: 200, afterTwips: 60, halfPoints: 28 },
  { level: 3, defaultId: 'Heading3', builtInName: 'heading 3', outlineLvl: 2, beforeTwips: 160, afterTwips: 40, halfPoints: 24 },
];

const escapeAttr = (value: string): string =>
  value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

const normName = (value: string): string => value.trim().toLowerCase().replace(/\s+/g, '');

function wordPrefixOf(xml: string): string {
  for (const m of xml.matchAll(/\sxmlns:([\w.-]+)\s*=\s*["']([^"']*)["']/g)) {
    if (m[2] === W_NS) return m[1];
  }
  return 'w';
}

function attrOf(openTag: string, prefix: string, local: string): string | undefined {
  const re = new RegExp(`\\s${prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}:${local}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = re.exec(openTag);
  return m ? (m[1] ?? m[2]) : undefined;
}

function buildHeadingStyleXml(spec: HeadingSpec, prefix: string, styleId: string, baseStyleId?: string): string {
  const p = prefix;
  const baseXml = baseStyleId
    ? `<${p}:basedOn ${p}:val="${escapeAttr(baseStyleId)}"/><${p}:next ${p}:val="${escapeAttr(baseStyleId)}"/>`
    : '';
  return (
    `<${p}:style ${p}:type="paragraph" ${p}:styleId="${escapeAttr(styleId)}">` +
    `<${p}:name ${p}:val="${spec.builtInName}"/>` +
    baseXml +
    `<${p}:uiPriority ${p}:val="9"/>` +
    `<${p}:qFormat/>` +
    `<${p}:pPr>` +
    `<${p}:keepNext/><${p}:keepLines/>` +
    `<${p}:spacing ${p}:before="${spec.beforeTwips}" ${p}:after="${spec.afterTwips}"/>` +
    `<${p}:outlineLvl ${p}:val="${spec.outlineLvl}"/>` +
    `</${p}:pPr>` +
    `<${p}:rPr>` +
    `<${p}:b/><${p}:bCs/>` +
    `<${p}:sz ${p}:val="${spec.halfPoints}"/><${p}:szCs ${p}:val="${spec.halfPoints}"/>` +
    `</${p}:rPr>` +
    `</${p}:style>`
  );
}

/**
 * Inspects `word/styles.xml`, appends definitions for any missing built-in paragraph heading
 * styles (`heading 1`, `heading 2`, `heading 3`), and promotes hidden/semiHidden heading 1–3
 * styles that lack `<w:qFormat/>` (inserting `<w:qFormat/>` at its valid CT_Style schema position
 * and skipping any style containing a revision tag).
 */
export function ensureHeadingStylesInXml(stylesXml: string): { xml: string; addedStyleIds: string[] } {
  const p = wordPrefixOf(stylesXml);
  const pEsc = p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // Non-greedy attribute capture so self-closing `<w:style …/>` never swallows the following `<w:style>`.
  const styleBlockRe = new RegExp(
    `<${pEsc}:style(\\b(?:[^>"']|"[^"]*"|'[^']*')*?)(?:/>|>([\\s\\S]*?)</${pEsc}:style>)`,
    'g',
  );
  const nameRe = new RegExp(`<${pEsc}:name\\b[^>]*\\s${pEsc}:val\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  // Matches `<w:semiHidden/>`, `<w:semiHidden w:val="1"/>`, `<w:hidden/>`, etc., ignoring explicit `0`/`false`.
  const hiddenRe = new RegExp(
    `<${pEsc}:(?:semiHidden|hidden)(?:\\s*/>|\\s+(?!${pEsc}:val\\s*=\\s*["'](?:0|false)["'])[^>]*>)`,
  );
  const qFormatRe = new RegExp(`<${pEsc}:qFormat\\b`);
  // CT_Style schema elements that must follow `<w:qFormat/>` (ECMA-376 §17.7.4.17).
  const afterQFormatRe = new RegExp(
    `<${pEsc}:(?:locked|personal|personalCompose|personalReply|rsid|pPr|rPr|tblPr|trPr|tcPr|tblStylePr)\\b`,
  );

  const foundLevels = new Set<HeadingLevel>();
  const usedIdsLower = new Set<string>();
  let defaultParaId: string | undefined;
  let fallbackNormalId: string | undefined;

  const splices: Array<{ start: number; end: number; replacement: string }> = [];

  for (const match of stylesXml.matchAll(styleBlockRe)) {
    const openAttrs = match[1] ?? '';
    const body = match[2] ?? '';
    const styleId = attrOf(openAttrs, p, 'styleId');
    if (styleId) usedIdsLower.add(styleId.toLowerCase());

    const type = attrOf(openAttrs, p, 'type') ?? 'paragraph';
    if (type !== 'paragraph') continue;

    const nameMatch = nameRe.exec(body);
    const nameVal = nameMatch ? (nameMatch[1] ?? nameMatch[2] ?? '') : '';
    const normalized = normName(nameVal);

    const isDefault = attrOf(openAttrs, p, 'default');
    if (!defaultParaId && styleId && (isDefault === '1' || isDefault === 'true')) {
      defaultParaId = styleId;
    }
    if (!fallbackNormalId && styleId && (styleId.toLowerCase() === 'normal' || normalized === 'normal')) {
      fallbackNormalId = styleId;
    }

    let promotedThisStyle = false;
    for (const spec of HEADING_SPECS) {
      if (normalized === `heading${spec.level}` || styleId?.toLowerCase() === spec.defaultId.toLowerCase()) {
        foundLevels.add(spec.level);
        if (!promotedThisStyle && body && hiddenRe.test(body) && !qFormatRe.test(body) && !/Change\b/.test(body) && match.index !== undefined) {
          const full = match[0];
          const openEnd = full.indexOf('>') + 1;
          const inner = full.slice(openEnd);
          const afterMatch = afterQFormatRe.exec(inner);
          const insertRel = afterMatch ? openEnd + afterMatch.index : full.lastIndexOf(`</${p}:style>`);
          if (insertRel >= openEnd) {
            const updated = `${full.slice(0, insertRel)}<${p}:qFormat/>${full.slice(insertRel)}`;
            splices.push({ start: match.index, end: match.index + full.length, replacement: updated });
            promotedThisStyle = true;
          }
        }
      }
    }
  }

  // Apply splices in reverse offset order (never uses String.replace so `$` sequences are never interpreted).
  let workingXml = stylesXml;
  for (let i = splices.length - 1; i >= 0; i -= 1) {
    const { start, end, replacement } = splices[i];
    workingXml = `${workingXml.slice(0, start)}${replacement}${workingXml.slice(end)}`;
  }
  const promoted = splices.length > 0;

  const missing = HEADING_SPECS.filter((spec) => !foundLevels.has(spec.level));
  if (missing.length === 0) {
    return { xml: workingXml, addedStyleIds: promoted ? ['(qFormat)'] : [] };
  }

  const baseId = defaultParaId ?? fallbackNormalId;
  const addedStyleIds: string[] = [];
  const fragments: string[] = [];

  for (const spec of missing) {
    let candidate = spec.defaultId;
    let suffix = 1;
    while (usedIdsLower.has(candidate.toLowerCase())) {
      candidate = `LexHeading${spec.level}${suffix === 1 ? '' : `_${suffix}`}`;
      suffix += 1;
    }
    usedIdsLower.add(candidate.toLowerCase());
    addedStyleIds.push(candidate);
    fragments.push(buildHeadingStyleXml(spec, p, candidate, baseId));
  }

  const closingTag = `</${p}:styles>`;
  const closeIdx = workingXml.lastIndexOf(closingTag);
  if (closeIdx !== -1) {
    const xml = `${workingXml.slice(0, closeIdx)}${fragments.join('')}${workingXml.slice(closeIdx)}`;
    return { xml, addedStyleIds };
  }

  // Handle self-closing `<w:styles .../>`.
  const selfCloseRe = new RegExp(`<${pEsc}:styles\\b([^>]*)/>`);
  if (selfCloseRe.test(workingXml)) {
    const xml = workingXml.replace(selfCloseRe, `<${p}:styles$1>${fragments.join('')}</${p}:styles>`);
    return { xml, addedStyleIds };
  }

  return { xml: workingXml, addedStyleIds: promoted ? ['(qFormat)'] : [] };
}

function buildMinimalStylesXml(): string {
  const normal =
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
    `<w:name w:val="Normal"/><w:qFormat/>` +
    `</w:style>`;
  const headings = HEADING_SPECS.map((spec) => buildHeadingStyleXml(spec, 'w', spec.defaultId, 'Normal')).join('');
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${W_NS}">${normal}${headings}</w:styles>`
  );
}

function nextRelId(relsXml: string): string {
  const used = new Set<string>();
  for (const m of relsXml.matchAll(/\sId\s*=\s*["']([^"']+)["']/g)) used.add(m[1]);
  let n = 1;
  while (used.has(`rId${n}`)) n += 1;
  return `rId${n}`;
}

function addStylesRel(relsXml: string): string {
  if (relsXml.includes(STYLES_REL_TYPE)) return relsXml;
  const rel = `<Relationship Id="${nextRelId(relsXml)}" Type="${STYLES_REL_TYPE}" Target="styles.xml"/>`;
  const closeIdx = relsXml.lastIndexOf('</Relationships>');
  if (closeIdx !== -1) {
    return `${relsXml.slice(0, closeIdx)}${rel}${relsXml.slice(closeIdx)}`;
  }
  if (/<Relationships\b[^>]*\/>/.test(relsXml)) {
    return relsXml.replace(/<Relationships\b([^>]*)\/>/, `<Relationships$1>${rel}</Relationships>`);
  }
  return relsXml;
}

function addStylesContentType(ctXml: string): string {
  if (/PartName\s*=\s*["']\/word\/styles\.xml["']/i.test(ctXml)) return ctXml;
  const override = `<Override PartName="/word/styles.xml" ContentType="${STYLES_CONTENT_TYPE}"/>`;
  const closeIdx = ctXml.lastIndexOf('</Types>');
  if (closeIdx !== -1) {
    return `${ctXml.slice(0, closeIdx)}${override}${ctXml.slice(closeIdx)}`;
  }
  if (/<Types\b[^>]*\/>/.test(ctXml)) {
    return ctXml.replace(/<Types\b([^>]*)\/>/, `<Types$1>${override}</Types>`);
  }
  return ctXml;
}

function resolveStylesPartPath(relsXml: string | undefined): string {
  if (!relsXml) return 'word/styles.xml';
  for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const attrs = m[1] ?? '';
    const type = /\sType\s*=\s*["']([^"']+)["']/.exec(attrs)?.[1];
    if (type !== STYLES_REL_TYPE) continue;
    const target = /\sTarget\s*=\s*["']([^"']+)["']/.exec(attrs)?.[1];
    if (!target) continue;
    const normalized = target.startsWith('/')
      ? path.posix.normalize(target).replace(/^\/+/, '')
      : path.posix.normalize(path.posix.join('word', target));
    if (normalized && !normalized.startsWith('..')) return normalized;
  }
  return 'word/styles.xml';
}

/**
 * Ensures `word/styles.xml` (or the styles part linked from `word/_rels/document.xml.rels`)
 * defines visible paragraph heading styles for levels 1–3.
 * Returns the exact input `bytes` unchanged when all three heading levels are already present and visible.
 */
export async function withHeadingStyles(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) return bytes;

  const relsPath = 'word/_rels/document.xml.rels';
  const relsEntry = zip.file(relsPath);
  const relsXml = relsEntry ? decodeXmlBytes(await relsEntry.async('uint8array'), false) : undefined;
  const stylesPartPath = resolveStylesPartPath(relsXml);

  const stylesEntry = zip.file(stylesPartPath) ?? zip.file('word/styles.xml');
  if (stylesEntry) {
    const stylesXml = decodeXmlBytes(await stylesEntry.async('uint8array'), false);
    const { xml: nextXml, addedStyleIds } = ensureHeadingStylesInXml(stylesXml);
    if (addedStyleIds.length === 0) return bytes;
    zip.file(stylesEntry.name, declaredAsUtf8(nextXml), { date: stylesEntry.date, createFolders: false });
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // Package has no styles part at all: create word/styles.xml and wire rels + content types deterministically.
  const deterministicDate = docEntry.date;
  zip.file('word/styles.xml', buildMinimalStylesXml(), { date: deterministicDate, createFolders: false });

  if (relsEntry && relsXml !== undefined) {
    zip.file(relsPath, declaredAsUtf8(addStylesRel(relsXml)), { date: relsEntry.date, createFolders: false });
  } else {
    const minimalRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdStyles1" Type="${STYLES_REL_TYPE}" Target="styles.xml"/>` +
      `</Relationships>`;
    zip.file(relsPath, minimalRels, { date: deterministicDate, createFolders: false });
  }

  const ctEntry = zip.file('[Content_Types].xml');
  if (ctEntry) {
    const ctXml = decodeXmlBytes(await ctEntry.async('uint8array'), false);
    zip.file('[Content_Types].xml', declaredAsUtf8(addStylesContentType(ctXml)), { date: ctEntry.date, createFolders: false });
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
