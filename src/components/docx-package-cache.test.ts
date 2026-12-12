/**
 * PR 6: the package cache of the window's save guards (docx-package-cache.ts). The guards give the same answers with a
 * warm cache as with a cold one, each ArrayBuffer object is decoded once (and only by its own identity), a failed decode
 * is not kept, and a warm hub copy (`savedBytes`) makes the checks of a save cheaper. Synthetic fixtures only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { performance } from 'node:perf_hooks';
import JSZip from 'jszip';
import { decodeStats, docxPackage } from './docx-package-cache';
import { docxDirtyParagraphs } from './dirty-paragraphs';
import { docxForeignPartChanges } from './story-guard';

const DIR = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor');
const FIXTURES = fs.readdirSync(DIR).filter((name) => name.endsWith('.docx')).sort();
const LAWYER = 'Jan Kowalski';

const read = (name: string): ArrayBuffer => {
  const bytes = fs.readFileSync(path.join(DIR, name));
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
};
/** A new ArrayBuffer object with the same bytes. */
const copy = (buffer: ArrayBuffer): ArrayBuffer => buffer.slice(0);

/** The package with the first text run of `part` changed (or the package as it is when it has no such part). */
async function edited(base: ArrayBuffer, part: string): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(base);
  const file = zip.file(part);
  if (!file) return copy(base);
  const xml = await file.async('string');
  zip.file(part, xml.includes('</w:t>') ? xml.replace(/<\/w:t>/, ' (zmiana)</w:t>') : `${xml}\n`);
  return zip.generateAsync({ type: 'arraybuffer' });
}

async function variants(base: ArrayBuffer): Promise<Array<[string, ArrayBuffer]>> {
  return [
    ['same bytes', copy(base)],
    ['body edited', await edited(base, 'word/document.xml')],
    ['footnotes edited', await edited(base, 'word/footnotes.xml')],
    ['header edited', await edited(base, 'word/header1.xml')],
    ['comments edited', await edited(base, 'word/comments.xml')],
    ['not a package', new TextEncoder().encode('not a zip').buffer as ArrayBuffer],
  ];
}

type Answers = { foreign: Array<string[] | null>; dirty: string[] | null };
async function answers(outgoing: ArrayBuffer, saved: ArrayBuffer): Promise<Answers> {
  const foreign = [await docxForeignPartChanges(outgoing, saved), await docxForeignPartChanges(outgoing, saved, LAWYER)];
  return { foreign, dirty: await docxDirtyParagraphs(outgoing, saved) };
}

test('PR 6: the guards answer the same with a warm cache as with a cold one, on every fixture', async () => {
  for (const name of FIXTURES) {
    const base = read(name);
    for (const [label, after] of await variants(base)) {
      // Cold: new ArrayBuffer objects for every call (nothing can come from the cache).
      const cold: Answers = {
        foreign: [await docxForeignPartChanges(copy(after), copy(base)), await docxForeignPartChanges(copy(after), copy(base), LAWYER)],
        dirty: await docxDirtyParagraphs(copy(after), copy(base)),
      };
      // Warm: the same objects, as the save of one revision and the flush right after it.
      const saved = copy(base);
      const outgoing = copy(after);
      const first = await answers(outgoing, saved);
      const second = await answers(outgoing, saved);
      // And the outgoing package of this save as the hub copy of the next one (the roles swap).
      const swappedCold = await answers(copy(base), copy(after));
      const swappedWarm = await answers(saved, outgoing);
      assert.deepEqual(first, cold, `${name} / ${label}: first warm call`);
      assert.deepEqual(second, cold, `${name} / ${label}: second warm call`);
      assert.deepEqual(swappedWarm, swappedCold, `${name} / ${label}: roles swapped`);
    }
  }
});

test('PR 6: the guards still refuse what they refused (a header edit, an assistant comment edit, an unreadable package)', async () => {
  const base = read('recenzja-lo.docx');
  const saved = copy(base);
  await docxForeignPartChanges(copy(base), saved, LAWYER); // warm the hub copy
  assert.deepEqual(await docxForeignPartChanges(await edited(base, 'word/header1.xml'), saved, LAWYER), ['word/header1.xml']);
  assert.ok((await docxForeignPartChanges(await edited(base, 'word/comments.xml'), saved, LAWYER))?.includes('word/comments.xml'));
  assert.deepEqual(await docxForeignPartChanges(await edited(base, 'word/comments.xml'), saved), ['word/comments.xml']);
  assert.equal(await docxForeignPartChanges(new Uint8Array([1, 2, 3]).buffer, saved, LAWYER), null);
  assert.equal(await docxDirtyParagraphs(new Uint8Array([1, 2, 3]).buffer, saved), null);
  assert.deepEqual(await docxForeignPartChanges(copy(base), saved, LAWYER), []);
});

test('PR 6: one decode per ArrayBuffer object; copies with the same bytes are decoded on their own', async () => {
  const base = read('umowa-lo.docx');
  const loads = decodeStats.loads;
  const [x, y] = await Promise.all([docxPackage(base), docxPackage(base)]);
  assert.equal(x, y, 'the same object gives the same decoded package');
  assert.equal(decodeStats.loads, loads + 1);
  const [bx, by] = await Promise.all([x.partBytes('word/document.xml'), y.partBytes('word/document.xml')]);
  assert.equal(bx, by, 'a part is read once');
  assert.equal(await x.partText('word/document.xml'), await y.partText('word/document.xml'));
  assert.equal(await x.paragraphSignatures(), await y.paragraphSignatures(), 'the signatures are computed once');
  assert.equal(await x.commentSources(), await y.commentSources(), 'the comment sources are read once');
  assert.equal(await x.partBytes('word/missing.xml'), undefined);

  const other = copy(base);
  const z = await docxPackage(other);
  assert.equal(decodeStats.loads, loads + 2, 'a copy is decoded on its own');
  assert.notEqual(z, x);
  assert.notEqual(z.zip, x.zip);
  assert.notEqual(await z.partBytes('word/document.xml'), bx);
  assert.deepEqual(await z.partBytes('word/document.xml'), bx);

  // The guards share the decode: a whole save + flush on cached buffers decodes nothing new.
  const before = decodeStats.loads;
  await docxForeignPartChanges(other, base, LAWYER);
  await docxDirtyParagraphs(other, base);
  assert.equal(decodeStats.loads, before);
  assert.equal(base.byteLength, fs.statSync(path.join(DIR, 'umowa-lo.docx')).size, 'the buffer is not transferred');
});

test('PR 6: a failed decode is not kept, and a buffer changed in place is decoded again', async () => {
  const bad = new TextEncoder().encode('not a zip at all').buffer as ArrayBuffer;
  const loads = decodeStats.loads;
  await assert.rejects(docxPackage(bad));
  await assert.rejects(docxPackage(bad));
  assert.equal(decodeStats.loads, loads + 2, 'a rejection is evicted, the next call decodes again');

  // The same object, first broken, then holding a package: the second call must not see the first failure.
  const good = read('a1-lo.docx');
  const buffer = new ArrayBuffer(good.byteLength);
  await assert.rejects(docxPackage(buffer));
  new Uint8Array(buffer).set(new Uint8Array(good));
  const pkg = await docxPackage(buffer);
  assert.ok(pkg.zip.file('word/document.xml'));

  // Changed in place after a successful decode (the guards never do it; the cache must still not serve stale parts).
  const body = await pkg.partText('word/document.xml');
  const other = new Uint8Array(await edited(good, 'word/document.xml'));
  if (other.byteLength === buffer.byteLength) {
    new Uint8Array(buffer).set(other);
  } else {
    // Different length: flip one byte of the zip comment area instead (still a different fingerprint).
    const view = new Uint8Array(buffer);
    view[view.length - 1] ^= 0xff;
  }
  const again = await docxPackage(buffer).catch(() => null);
  assert.notEqual(again, pkg, 'a buffer changed in place is not served from the cache');
  assert.ok(body);
});

test('PR 6: on p3000-lo.docx a warm hub copy (savedBytes) cuts the time of the save checks', async () => {
  const base = read('p3000-lo.docx');
  const outgoing = await edited(base, 'word/document.xml');
  const rounds = 15;
  // The flush answer of LibreOffice output without paraIds is null ("unknown"); it is the same cold and warm.
  const expected = await docxDirtyParagraphs(copy(outgoing), copy(base));
  const warmSaved = copy(base);
  await docxForeignPartChanges(copy(outgoing), warmSaved, LAWYER); // savedBytes decoded by the previous save
  const once = async (saved: ArrayBuffer): Promise<{ foreign: number; dirty: number; loads: number }> => {
    const loads = decodeStats.loads;
    let t = performance.now();
    assert.deepEqual(await docxForeignPartChanges(copy(outgoing), saved, LAWYER), []);
    const foreign = performance.now() - t;
    t = performance.now();
    assert.deepEqual(await docxDirtyParagraphs(copy(outgoing), saved), expected);
    return { foreign, dirty: performance.now() - t, loads: decodeStats.loads - loads };
  };
  // The fastest round: the cost of the work itself, least disturbed by GC and the machine's load.
  const fastest = (values: number[]) => Math.min(...values);
  for (let i = 0; i < 2; i++) { await once(copy(base)); await once(warmSaved); } // JIT warm-up
  const cold: Array<Awaited<ReturnType<typeof once>>> = [];
  const warm: Array<Awaited<ReturnType<typeof once>>> = [];
  // Interleaved, so both see the same load on the machine.
  for (let i = 0; i < rounds; i++) {
    cold.push(await once(copy(base)));
    warm.push(await once(warmSaved));
  }
  // The deterministic guarantee: a cold save decodes the hub copy once more, a warm one never.
  // Wall-clock timings are printed for observation rather than asserted so loaded CI VMs never flake on a ~4 ms margin.
  assert.ok(cold.every((round) => round.loads === 3), 'cold: the hub copy once (shared by both guards) and each outgoing copy');
  assert.ok(warm.every((round) => round.loads === 2), 'warm: only the two outgoing copies');
  // Real save+flush path passes the SAME outgoing ArrayBuffer to both guards: only 1 decode when savedBytes is warm.
  const sharedOutgoing = copy(outgoing);
  const sharedLoadsBefore = decodeStats.loads;
  assert.deepEqual(await docxForeignPartChanges(sharedOutgoing, warmSaved, LAWYER), []);
  assert.deepEqual(await docxDirtyParagraphs(sharedOutgoing, warmSaved), expected);
  assert.equal(decodeStats.loads - sharedLoadsBefore, 1, 'warm savedBytes + shared outgoing => single decode across both guards');
  const c = { foreign: fastest(cold.map((r) => r.foreign)), dirty: fastest(cold.map((r) => r.dirty)) };
  const w = { foreign: fastest(warm.map((r) => r.foreign)), dirty: fastest(warm.map((r) => r.dirty)) };
  console.log(`p3000-lo.docx per save (fastest of ${rounds}): foreignParts cold ${c.foreign.toFixed(2)} ms -> warm ${w.foreign.toFixed(2)} ms; dirtyParagraphs cold ${c.dirty.toFixed(2)} ms -> warm ${w.dirty.toFixed(2)} ms`);
});
