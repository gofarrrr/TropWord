/**
 * R2g: randomized decisions. Each iteration makes 2–4 proposals in one paragraph (adjacent ranges, identical words,
 * deletions, word pairs), decides them in a random order and compares the paragraph with the model. A refusal is
 * allowed only when it leaves the text unchanged. One document holds 20 paragraphs, one iteration each.
 * LEXDOCX_RANDOM_ITER sets the number of iterations per engine (default 30, up to about 30 s per engine; 200 for a long run).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { ENGINES, openCase } from '../../tests/acceptance/helpers';
import { anchorText, decide, expectedVisible, paragraphsDocument, propose, type ModelProposal } from '../../tests/acceptance/proposal-model';

const ITERATIONS = Number(process.env.LEXDOCX_RANDOM_ITER ?? 30);
const PER_DOCUMENT = 20;
const WORDS = ['kot', 'pies', 'w', 'kasetce', 'kot', 'ma', 'dom', 'kot'];
const REPLACEMENTS = ['pies', 'XYZ', '', 'kot', 'nowy tekst'];

function random(seed: number) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

interface Plan {
  text: string;
  proposals: Array<Pick<ModelProposal, 'start' | 'end' | 'newText'>>;
  decisions: Array<[number, 'accept' | 'reject']>;
}

function plan(next: () => number): Plan {
  const pick = <T>(items: readonly T[]) => items[Math.floor(next() * items.length)];
  const count = 5 + Math.floor(next() * 3);
  const words = Array.from({ length: count }, () => pick(WORDS));
  const text = `${words.join(' ')}.`;
  const spans: Array<[number, number]> = [];
  let at = 0;
  for (const word of words) {
    spans.push([at, at + word.length]);
    at += word.length + 1;
  }
  const proposals: Plan['proposals'] = [];
  const wanted = 2 + Math.floor(next() * 3);
  for (let tries = 0; proposals.length < wanted && tries < 40; tries += 1) {
    const i = Math.floor(next() * spans.length);
    const shape = Math.floor(next() * 3);
    let [start, end] = spans[i];
    if (shape === 1 && i > 0) start -= 1; // the word with the space before it
    if (shape === 2 && i + 1 < spans.length) end = spans[i + 1][1]; // two words
    const newText = pick(REPLACEMENTS);
    if (newText === text.slice(start, end)) continue;
    if (proposals.some((p) => start < p.end && end > p.start)) continue; // disjoint, touching allowed
    proposals.push({ start, end, newText });
  }
  const order = proposals.map((_, index) => index).sort(() => next() - 0.5);
  const decisions = order.map((index) => [index, next() < 0.5 ? 'accept' : 'reject'] as [number, 'accept' | 'reject']);
  return { text, proposals, decisions };
}

for (const engine of ENGINES) {
  const documents = Math.ceil(ITERATIONS / PER_DOCUMENT);
  for (let d = 0; d < documents; d += 1) {
    test(`R2g ${engine}: randomized decisions, document ${d + 1}/${documents}`, async (t) => {
      const seed = 2000 + d;
      const next = random(seed);
      const plans = Array.from({ length: Math.min(PER_DOCUMENT, ITERATIONS - d * PER_DOCUMENT) }, () => plan(next));
      const c = await openCase(engine, 'a1-lo', undefined, await paragraphsDocument(plans.map((p) => p.text)));
      t.after(c.cleanup);
      const counts = { proposals: 0, proposalsRefused: 0, decisions: 0, decisionsRefused: 0 };
      t.after(() => t.diagnostic(`${engine} ${JSON.stringify(counts)}`));
      for (const [index, item] of plans.entries()) {
        const anchorId = `p_${String(index + 1).padStart(3, '0')}`;
        const proposals: ModelProposal[] = [];
        const log: string[] = [];
        for (const p of item.proposals) {
          const refused = await propose(c, anchorId, item.text, proposals, { ...p, state: 'pending' });
          counts.proposals += 1;
          if (refused) counts.proposalsRefused += 1;
          log.push(`propose ${p.start}-${p.end}→"${p.newText}"${refused ? ` refused: ${refused}` : ''}`);
        }
        for (const [i, action] of item.decisions) {
          if (proposals[i].state !== 'pending') continue;
          const refused = await decide(c, anchorId, proposals[i], action);
          counts.decisions += 1;
          if (refused) counts.decisionsRefused += 1;
          log.push(`${action} ${i}${refused ? ` refused: ${refused}` : ''}`);
        }
        assert.equal(await anchorText(c, anchorId), expectedVisible(item.text, proposals), `seed ${seed}, ${anchorId} "${item.text}": ${log.join('; ')}`);
      }
    });
  }
}
