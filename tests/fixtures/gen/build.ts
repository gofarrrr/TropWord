/**
 * Writes the frozen FX-6 [GEN] files next to this script and the table of SHA-256 sums for `OPIS.md`.
 * Run: `npx tsx tests/fixtures/gen/build.ts`. The sums are printed; copy them into `OPIS.md` when a case changes.
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { buildFx6, FX6_CASES } from './cases';

const here = import.meta.dirname;
for (const fx6 of FX6_CASES) {
  const bytes = await buildFx6(fx6);
  fs.writeFileSync(path.join(here, `${fx6.name}.docx`), bytes);
  console.log(`| \`${fx6.name}.docx\` | ${fx6.description} | \`${crypto.createHash('sha256').update(bytes).digest('hex')}\` |`);
}
