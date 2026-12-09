/**
 * R5: a hub test that states an engine on purpose. Since R5 the product default is folio, so a hub test that does not name an
 * engine runs on folio. A test written for what only the old engine does (its own refusal wording, manual paragraph edits
 * of the sheet window, changes in headers that folio leaves to Word, a byte oracle that the old engine satisfies and folio
 * satisfies only canonically) stays green by saying so: `testOnOoxml(...)` instead of `test(...)`, and the helper that
 * builds the hub passes `pinnedEngine()` to `new LexDocxHubService(dir, author, pinnedEngine())`.
 *
 * Top-level tests of one file run one after another, so a module-level variable is enough. Nothing is skipped or removed:
 * every pinned test still runs, on the old engine, and appears in docs/review/triage-testow-folio.md with the test that
 * guards the same risk on folio. Test code only.
 */
import test, { type TestContext, type TestOptions } from 'node:test';
import type { EngineKind } from '../../src/core/engine-session';

let pinned: EngineKind | undefined;

/** The engine the running test asked for, or `undefined` for the product default (`LEXDOCX_ENGINE`, folio since R5). */
export const pinnedEngine = (): EngineKind | undefined => pinned;

type Body = (t: TestContext) => void | Promise<void>;

/**
 * `LEX_UNPIN=1` runs the pinned tests on the default engine instead (folio): the way to see what each pinned test says about
 * folio today (docs/review/triage-testow-folio.md). Their names then carry `[unpinned]`; they are expected to fail in part.
 */
const unpinned = process.env.LEX_UNPIN === '1';

/** Like `test`, but the hub of this test runs on the old `ooxml` engine, whatever the default is. */
export function testOnOoxml(name: string, fn: Body): Promise<void>;
export function testOnOoxml(name: string, options: TestOptions, fn: Body): Promise<void>;
export function testOnOoxml(name: string, optionsOrFn: TestOptions | Body, maybeFn?: Body): Promise<void> {
  const options: TestOptions = typeof optionsOrFn === 'function' ? {} : optionsOrFn;
  const fn = (typeof optionsOrFn === 'function' ? optionsOrFn : maybeFn)!;
  return test(`[${unpinned ? 'unpinned' : 'ooxml'}] ${name}`, options, async (t) => {
    pinned = unpinned ? undefined : 'ooxml';
    try {
      await fn(t);
    } finally {
      pinned = undefined;
    }
  });
}
