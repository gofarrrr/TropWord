/**
 * Worker thread entry for R6b version comparison in a source checkout (tsx). The body lives in
 * compare-worker-main.ts; the prebuilt hub (dist/hub.mjs) uses the bundled dist/compare-worker.mjs instead.
 */
import { register } from 'tsx/esm/api';

register();
await import('./compare-worker-main.ts');
