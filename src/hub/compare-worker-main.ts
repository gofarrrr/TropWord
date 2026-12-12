/**
 * Worker thread body for R6b version comparison.
 * Runs `compareVersions` off the hub's HTTP/WebSocket event loop so the window stays usable
 * while Docxodus WASM compares large documents (~5 s). Loaded lazily on first compare only.
 *
 * Started either through `compare-worker.mjs` (source checkout: registers tsx first) or as the
 * prebuilt `dist/compare-worker.mjs` bundle next to `dist/hub.mjs` (no tsx; see scripts/build-server.mjs).
 */
import { parentPort } from 'node:worker_threads';

let compareModPromise: Promise<typeof import('../core/compare-versions')> | null = null;
function loadCompareModule() {
  if (!compareModPromise) {
    compareModPromise = import('../core/compare-versions');
  }
  return compareModPromise;
}

if (parentPort) {
  const port = parentPort;
  port.on('message', async (msg) => {
    const { id, left, right, options } = msg;
    try {
      const { compareVersions } = await loadCompareModule();
      const leftBytes = left instanceof Uint8Array ? left : new Uint8Array(left);
      const rightBytes = right instanceof Uint8Array ? right : new Uint8Array(right);
      const result = await compareVersions(leftBytes, rightBytes, options);
      port.postMessage({ id, result });
    } catch (error) {
      port.postMessage({
        id,
        error: error instanceof Error ? error.message : String(error),
      });
    }
  });
}
