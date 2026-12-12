import { useCallback, useEffect, useLayoutEffect, useRef } from 'react';

const useIsomorphicLayoutEffect = typeof window !== 'undefined' ? useLayoutEffect : useEffect;

/**
 * Returns a function with a stable identity that always calls the latest `fn`.
 * Lets non-memoized handlers be passed to React.memo children without defeating the memo.
 * Intended for event handlers (not for calling during render).
 */
export function useStableHandler<T extends (...args: any[]) => any>(fn: T): T {
  const ref = useRef<T>(fn);
  useIsomorphicLayoutEffect(() => {
    ref.current = fn;
  });
  return useCallback(((...args: Parameters<T>) => ref.current(...args)) as T, []);
}
