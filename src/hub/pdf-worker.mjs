/**
 * Worker thread entry for R6c clean PDF export in a source checkout (tsx). The body lives in
 * pdf-worker-main.ts; the prebuilt hub (dist/hub.mjs) uses the bundled dist/pdf-worker.mjs instead.
 */
import { register } from 'tsx/esm/api';

register();
await import('./pdf-worker-main.ts');
