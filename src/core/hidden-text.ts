import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import { applyXmlEdits, type XmlEdit } from './ooxml-structure';
import { findCommentParts } from './comment-parts';
import { xmlPartNames } from './xml-parts';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';
import { flattenScoped, isWordElement, scopedAttribute, scopeXml, wordNamespaces, type ScopedElement } from './xml-scope';

/**
 * R4g B4: hidden text. A run whose properties carry `w:vanish`, `w:specVanish` or `w:webHidden` (and not switched off with
 * `w:val` 0, false or off) is not shown in Word but is in the file; it would travel to the other side. The check reads the
 * formatting set directly on the text, in the body, headers, footers, footnotes, endnotes and comments. Text hidden by a
 * character style is not covered, and the sentence says so.
 */
export interface HiddenTextFinding {
  part: string;
  /** Where the part is, in words. */
  place: string;
  /** Runs with text that are hidden in this part. */
  runs: number;
  /** The hidden text, in the order of the part (the fingerprint covers it; the sentence does not print it). */
  texts: string[];
}

const hiddenProperties = ['vanish', 'specVanish', 'webHidden'];
const off = new Set(['0', 'false', 'off']);

function placeOf(part: string, commentParts: ReadonlySet<string>): string {
  if (commentParts.has(part)) return `komentarze (${part})`;
  if (/^word\/document\.xml$/i.test(part)) return 'treść główna';
  if (/^word\/header[^/]*\.xml$/i.test(part)) return `nagłówek (${part})`;
  if (/^word\/footer[^/]*\.xml$/i.test(part)) return `stopka (${part})`;
  if (/^word\/footnotes[^/]*\.xml$/i.test(part)) return `przypisy dolne (${part})`;
  if (/^word\/endnotes[^/]*\.xml$/i.test(part)) return `przypisy końcowe (${part})`;
  return `część ${part}`;
}

const mathNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

/** A run (of the text or of an equation) whose own properties carry hidden formatting is hidden as a whole. */
function isHiddenRun(run: ScopedElement): boolean {
  const properties = run.children.find((child) => isWordElement(child, 'rPr'));
  return Boolean(properties?.children.some((child) =>
    hiddenProperties.some((name) => isWordElement(child, name)) &&
    !off.has((scopedAttribute(child, wordNamespaces, 'val') ?? '').trim().toLowerCase())));
}

const isRun = (element: ScopedElement): boolean => isWordElement(element, 'r') || (element.local === 'r' && element.ns === mathNamespace);

/** Everything in a run that carries text: w:t, w:delText, w:instrText, w:delInstrText, w:sym (its character code) and m:t. */
function textOf(xml: string, element: ScopedElement): string {
  return flattenScoped(element.children).map((child) => {
    if (['t', 'delText', 'instrText', 'delInstrText'].some((name) => isWordElement(child, name)) || (child.local === 't' && child.ns === mathNamespace)) {
      return xml.slice(child.span.openEnd, child.span.closeStart).replace(/<[^>]+>/g, '');
    }
    if (isWordElement(child, 'sym')) return `[symbol ${scopedAttribute(child, wordNamespaces, 'char') ?? ''}]`;
    return '';
  }).join('');
}

async function candidateParts(zip: JSZip): Promise<Array<[string, string]>> {
  const found: Array<[string, string]> = [];
  for (const name of await xmlPartNames(zip)) {
    const xml = decodeXmlBytes(await zip.file(name)!.async('uint8array'), false);
    if (/vanish|webHidden/i.test(xml)) found.push([name, xml]);
  }
  return found;
}

/**
 * The hidden units of one part: a hidden run as a whole, and a simple field (w:fldSimple) whose every run is hidden together with its
 * instruction (the attribute w:instr is text the reader never sees). A unit inside another unit is not counted twice.
 */
function hiddenRuns(xml: string): Array<{ element: ScopedElement; text: string }> {
  const units: Array<{ element: ScopedElement; text: string }> = [];
  const visit = (element: ScopedElement): void => {
    if (isWordElement(element, 'fldSimple')) {
      const runs = element.children.filter(isRun);
      if (runs.length > 0 && runs.every(isHiddenRun)) {
        units.push({ element, text: `${scopedAttribute(element, wordNamespaces, 'instr') ?? ''}${textOf(xml, element)}` });
        return;
      }
    }
    if (isRun(element) && isHiddenRun(element)) {
      const text = textOf(xml, element);
      if (text.length > 0) units.push({ element, text });
      return;
    }
    element.children.forEach(visit);
  };
  scopeXml(xml).forEach(visit);
  return units;
}

export async function findHiddenText(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<HiddenTextFinding[]> {
  const zip = await JSZip.loadAsync(bytes);
  const comments = new Set((await findCommentParts(zip)).comments);
  const findings: HiddenTextFinding[] = [];
  for (const [part, xml] of await candidateParts(zip)) {
    const runs = hiddenRuns(xml);
    if (runs.length > 0) findings.push({ part, place: placeOf(part, comments), runs: runs.length, texts: runs.map((run) => run.text) });
  }
  return findings.sort((a, b) => a.part.localeCompare(b.part));
}

/** The number of places and the fingerprint of what was found (the decision of the lawyer is bound to it). */
export function hiddenTextFingerprint(findings: readonly HiddenTextFinding[]): string {
  return createHash('sha256').update(JSON.stringify(findings.map((finding) => [finding.part, finding.texts]))).digest('hex');
}

/**
 * R4h B4: what the lawyer is asked to decide about. The start of each hidden text, with its place, so that "keep" is a decision
 * on something read: at most `perPlace` texts of a part and `chars` characters of each (a longer text ends with an ellipsis).
 */
export function hiddenTextPreviews(findings: readonly HiddenTextFinding[], chars = 80, perPlace = 3): string[] {
  return findings.flatMap((finding) => {
    const shown = finding.texts.slice(0, perPlace).map((text) => {
      const flat = text.replace(/\s+/g, ' ').trim();
      return `${finding.place}: „${flat.length > chars ? `${flat.slice(0, chars)}…` : flat}”`;
    });
    if (finding.texts.length > perPlace) shown.push(`${finding.place}: oraz ${finding.texts.length - perPlace} kolejnych (nie pokazano)`);
    return shown;
  });
}

export function hiddenTextPlaces(findings: readonly HiddenTextFinding[]): number {
  return findings.reduce((sum, finding) => sum + finding.runs, 0);
}

/** The sentence of the refusal and of the lists of blockers; its numbers are what the check counted. */
export function hiddenTextMessage(findings: readonly HiddenTextFinding[]): string {
  const where = findings.map((finding) => `${finding.place}: ${finding.runs}`).join('; ');
  return `Dokument zawiera tekst ukryty (liczba miejsc: ${hiddenTextPlaces(findings)}). Miejsca: ${where}. Sprawdzono przebiegi z ukrytym formatowaniem ustawionym bezpośrednio na tekście (nie w stylach); przebieg ukryty liczy się w całości, w tym: tekst (w:t), tekst usunięty (w:delText), kody pól (w:instrText, w:delInstrText, w:fldSimple), symbole (w:sym), tekst równań (m:t). Wybierz w oknie eksportu, czy usunąć ten tekst z pliku, czy go zachować.`;
}

export const hiddenTextStaleMessage = 'Ukryty tekst w dokumencie zmienił się po decyzji. Otwórz okno eksportu i zdecyduj jeszcze raz.';

/** Takes every hidden run with text out of the package (the working copy is not touched, this is for the file that goes out). */
export async function removeHiddenText(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<{ buffer: Uint8Array; removedRuns: number }> {
  const original = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes as ArrayBuffer);
  const zip = await JSZip.loadAsync(bytes);
  let removedRuns = 0;
  for (const [part, xml] of await candidateParts(zip)) {
    const runs = hiddenRuns(xml);
    if (runs.length === 0) continue;
    const edits: XmlEdit[] = runs.map((run) => ({ span: { start: run.element.span.start, end: run.element.span.end }, replacement: '' }));
    removedRuns += runs.length;
    zip.file(part, declaredAsUtf8(applyXmlEdits(xml, edits)));
  }
  if (removedRuns === 0) return { buffer: original, removedRuns: 0 };
  const buffer = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const left = await findHiddenText(buffer);
  if (left.length > 0) throw new Error(`Nie udało się usunąć całego ukrytego tekstu (liczba miejsc, które zostały: ${hiddenTextPlaces(left)}). Eksport przerwano.`);
  return { buffer, removedRuns };
}
