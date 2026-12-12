import assert from 'node:assert/strict';
import test from 'node:test';
import * as React from 'react';
import { useStableHandler } from './useStableHandler';

// Minimal hook dispatcher so the hook can be driven across "renders" without a DOM.
function createHarness() {
  const internals = (React as any).__CLIENT_INTERNALS_DO_NOT_USE_OR_WARN_USERS_THEY_CANNOT_UPGRADE;
  const slots: any[] = [];
  let cursor = 0;
  let effects: Array<() => void> = [];
  const dispatcher = {
    useRef: (init: unknown) => (slots[cursor] ??= { current: init }, slots[cursor++]),
    useCallback: (fn: unknown) => (slots[cursor] ??= fn, slots[cursor++]),
    useEffect: (fn: () => void) => { effects.push(fn); },
    useLayoutEffect: (fn: () => void) => { effects.push(fn); },
  };
  return function render<T>(fn: () => T): T {
    const prev = internals.H;
    internals.H = dispatcher;
    cursor = 0;
    effects = [];
    try {
      const out = fn();
      effects.forEach((e) => e());
      return out;
    } finally {
      internals.H = prev;
    }
  };
}

test('useStableHandler keeps identity across renders and calls the latest closure', () => {
  const render = createHarness();
  const seen: string[] = [];
  const first = render(() => useStableHandler((x: number) => { seen.push(`a${x}`); return 1; }));
  const second = render(() => useStableHandler((x: number) => { seen.push(`b${x}`); return 2; }));
  assert.equal(first, second);
  assert.equal(second(5), 2);
  assert.deepEqual(seen, ['b5']);
});
