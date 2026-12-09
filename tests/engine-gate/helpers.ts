/**
 * Wspolne narzedzia bramki silnika (R0): fikstury, adapter FolioDocxReviewer (port drivera folio z sondy porownawczej),
 * odczyt czesci pakietu i zapis wynikow niewiadomych. Tylko dla testow; nic stad nie trafia na sciezke produkcyjna.
 */
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import {
  FolioDocxReviewer,
  createFolioAITextRangeHandle,
  type FolioReviewChange,
  type FolioReviewComment,
} from '@stll/folio-core/server';
import { decodeXmlBytes } from '../../src/core/xml-text';
import {
  canonicalizeBlocks,
  diffCanonical,
  listRevisions,
  nonTextInventory,
  type CanonDiff,
  type CanonOptions,
  type PackageParts,
  type RevisionInfo,
} from '../../src/core/canon-xml';

export const AI = 'Asystent';
export const JAN = 'Jan Kowalski';
export const LAWYER = 'mec. Anna Nowak';

const fixturesDir = path.join(import.meta.dirname, '..', 'fixtures', 'edytor');
export const outDir = path.join(import.meta.dirname, '..', '..', 'out', 'engine-gate');

export function fixture(name: string): Buffer {
  return fs.readFileSync(path.join(fixturesDir, `${name}.docx`));
}

export const toArrayBuffer = (bytes: Uint8Array): ArrayBuffer => {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
};

export async function loadParts(bytes: Uint8Array): Promise<PackageParts> {
  const zip = await JSZip.loadAsync(bytes);
  const parts: PackageParts = new Map();
  for (const [name, entry] of Object.entries(zip.files)) if (!entry.dir) parts.set(name, await entry.async('uint8array'));
  return parts;
}

export const partText = (parts: PackageParts, name: string): string => {
  const bytes = parts.get(name);
  return bytes ? decodeXmlBytes(bytes, false) : '';
};

export async function buildPackage(parts: Record<string, string | Uint8Array>): Promise<Buffer> {
  const zip = new JSZip();
  for (const [name, content] of Object.entries(parts)) zip.file(name, content);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export interface OpResult {
  ok: boolean;
  reason?: string;
}

export type SaveKind = 'selective' | 'full-repack';

/** Jednolita powierzchnia FolioDocxReviewer uzywana przez wszystkie testy bramki. */
export class FolioSession {
  lastSave: SaveKind | null = null;
  lastRepackReason: string | null = null;
  private seq = 0;

  private constructor(readonly reviewer: FolioDocxReviewer, readonly author: string) {}

  static async open(bytes: Uint8Array, author = AI): Promise<FolioSession> {
    return new FolioSession(await FolioDocxReviewer.fromBuffer(toArrayBuffer(bytes), { author }), author);
  }

  private opId(): string {
    this.seq += 1;
    return `op${this.seq}`;
  }

  private findBlock(find: string) {
    return this.reviewer.snapshot().blocks.find((block) => 'text' in block && typeof block.text === 'string' && block.text.includes(find));
  }

  /** Propozycja zamiany tekstu w sledzonych zmianach. `refuseCrossAuthor` wlacza strazniki cudzych zmian folio. */
  propose(find: string, replace: string, opt: { refuseCrossAuthor?: boolean; story?: 'header' | 'footer' } = {}): OpResult & { raw?: string } {
    const batchFor = (blockId: string) => ({
      version: 1 as const,
      operations: [{ id: this.opId(), type: 'replaceInBlock' as const, blockId, find, replace }],
      ...(opt.refuseCrossAuthor ? { existingRevisions: 'refuse-cross-author' as const } : {}),
    });
    if (opt.story) {
      for (const story of this.reviewer.listStories().filter((s) => s.handle.type === opt.story)) {
        const snapshot = this.reviewer.snapshotStory(story.handle as never);
        const block = snapshot?.blocks.find((b) => 'text' in b && typeof b.text === 'string' && b.text.includes(find));
        if (!snapshot || !block) continue;
        const result = this.reviewer.applyDocumentOperationsToStory({
          story: story.handle as never,
          snapshot,
          undefinedReferences: 'refuse',
          batch: batchFor(block.id),
        });
        return { ok: result.applied.length > 0, reason: JSON.stringify(result.skipped).slice(0, 300) };
      }
      return { ok: false, reason: `nie znaleziono tekstu w ${opt.story}` };
    }
    const block = this.findBlock(find);
    if (!block) return { ok: false, reason: 'nie znaleziono tekstu' };
    const result = this.reviewer.applyDocumentOperations(batchFor(block.id), { undefinedReferences: 'refuse' });
    return { ok: result.applied.length > 0, reason: result.applied.length ? undefined : JSON.stringify(result.skipped).slice(0, 300) };
  }

  comment(quote: string, text: string): OpResult {
    const block = this.findBlock(quote);
    if (!block || !('text' in block)) return { ok: false, reason: 'nie znaleziono cytatu' };
    const start = block.text.indexOf(quote);
    const range = createFolioAITextRangeHandle({ blockId: block.id, text: block.text, startOffset: start, endOffset: start + quote.length });
    if (!range) return { ok: false, reason: 'nie udalo sie zbudowac zakresu' };
    const result = this.reviewer.applyOperations([{ id: this.opId(), type: 'commentOnRange', range, comment: { text } }], { undefinedReferences: 'refuse' });
    return { ok: result.applied.length > 0, reason: result.applied.length ? undefined : JSON.stringify(result.skipped).slice(0, 300) };
  }

  reply(parentText: string, text: string, author = this.author): OpResult {
    const parent = this.reviewer.getComments().find((c) => c.text.includes(parentText));
    if (!parent) return { ok: false, reason: 'nie znaleziono komentarza' };
    const reply = this.reviewer.replyTo(parent, { text, author, initials: author.slice(0, 1) });
    return { ok: !!reply };
  }

  comments(): FolioReviewComment[] {
    return this.reviewer.getComments();
  }

  changes(filter: { author?: string } = {}): FolioReviewChange[] {
    return this.reviewer.getChanges(filter);
  }

  /** Rozstrzyga zmiany autora (opcjonalnie zawezone do tekstow); zwraca liczbe pozostalych po decyzji. */
  resolve(filter: { author: string; texts?: string[] }, action: 'accept' | 'reject'): { matched: number; resolved: number; left: number } {
    const pick = () => this.reviewer.getChanges({ author: filter.author }).filter((c) => !filter.texts || filter.texts.includes(c.text.trim()));
    const chosen = pick();
    let resolved = 0;
    for (const change of chosen) if (action === 'accept' ? this.reviewer.acceptChange(change.id) : this.reviewer.rejectChange(change.id)) resolved += 1;
    return { matched: chosen.length, resolved, left: pick().length };
  }


  /**
   * Naglowki i stopki nie sa objete getChanges(): zmiany tej historii czyta readReviewedStory. Probuje rozstrzygnac
   * kazda zmiane autora po id; gdy API odmawia, rozstrzyga CALA historie (resolveReviewedStory).
   */
  resolveHeadersFooters(author: string, action: 'accept' | 'reject'): Array<{ story: string; changesByAuthor: number; byId: number; wholeStory: boolean | null; otherAuthorsInStory: number }> {
    const out: Array<{ story: string; changesByAuthor: number; byId: number; wholeStory: boolean | null; otherAuthorsInStory: number }> = [];
    for (const story of this.reviewer.listStories().filter((s) => s.handle.type === 'header' || s.handle.type === 'footer')) {
      const reviewed = this.reviewer.readReviewedStory({ story: story.handle as never, view: 'current-markup' });
      const mine = (reviewed?.changes ?? []).filter((c) => c.author === author);
      if (!mine.length) continue;
      let byId = 0;
      for (const change of mine) if (action === 'accept' ? this.reviewer.acceptChange(change.id) : this.reviewer.rejectChange(change.id)) byId += 1;
      const others = (reviewed?.changes ?? []).filter((c) => c.author !== author).length;
      const wholeStory = byId < mine.length ? this.reviewer.resolveReviewedStory({ story: story.handle as never, view: action === 'accept' ? 'final' : 'original' }) : null;
      out.push({ story: JSON.stringify(story.handle), changesByAuthor: mine.length, byId, wholeStory, otherAuthorsInStory: others });
    }
    return out;
  }

  async save(repack: 'allow' | 'refuse' = 'allow'): Promise<Buffer> {
    const result = await this.reviewer.save({ repack });
    if (result.type === 'repackRefused') {
      this.lastSave = null;
      this.lastRepackReason = String(result.reason);
      throw new Error(`repackRefused: ${result.reason}`);
    }
    this.lastSave = result.type;
    this.lastRepackReason = result.type === 'full-repack' ? String(result.reason) : null;
    return Buffer.from(result.buffer);
  }

  async reopen(): Promise<FolioSession> {
    return FolioSession.open(await this.save(), this.author);
  }
}

export interface Canon {
  parts: PackageParts;
  documentXml: string;
}

export async function canonOf(bytes: Uint8Array): Promise<Canon> {
  const parts = await loadParts(bytes);
  return { parts, documentXml: partText(parts, 'word/document.xml') };
}

export function compareDocument(a: Canon, b: Canon, opt: CanonOptions = {}): CanonDiff {
  return diffCanonical(canonicalizeBlocks(a.documentXml, opt), canonicalizeBlocks(b.documentXml, opt));
}

export function inventoryLost(a: Canon, b: Canon): Record<string, [number, number]> {
  const ia = nonTextInventory(a.documentXml);
  const ib = nonTextInventory(b.documentXml);
  const lost: Record<string, [number, number]> = {};
  for (const [key, count] of Object.entries(ia)) if ((ib[key] ?? 0) < count) lost[key] = [count, ib[key] ?? 0];
  return lost;
}

export const revisionsBy = (parts: PackageParts, author: string): RevisionInfo[] => listRevisions(parts).filter((r) => r.author === author);

/** Podpis zmian autora: czesc, rodzaj, id, autor, data, kanoniczny zapis (id=false pomija id i uzywa tekstu). */
export function authorSignature(parts: PackageParts, author: string, withIds = true): string[] {
  return revisionsBy(parts, author).map((r) => JSON.stringify([r.part, r.kind, withIds ? r.id : null, r.author, r.date, withIds ? r.canon : r.text]));
}

/** Zapisuje wynik niewiadomej (liczby) do out/engine-gate/<id>.json, gdzie zbiera je ADR-003; wypisuje tez na stdout. */
export function record(id: string, data: Record<string, unknown>): void {
  fs.mkdirSync(outDir, { recursive: true });
  fs.writeFileSync(path.join(outDir, `${id}.json`), JSON.stringify(data, null, 2));
  console.log(`[${id}] ${JSON.stringify(data)}`);
}
