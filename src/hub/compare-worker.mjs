/**
 * Worker thread entry for R6b version comparison.
 * Runs `compareVersions` off the hub's HTTP/WebSocket event loop so the window stays usable
 * while Docxodus WASM compares large documents (~5 s). Loaded lazily on first compare only.
 */
import { parentPort } from 'node:worker_threads';
import { register } from 'tsx/esm/api';

register();

let compareModPromise = null;
function loadCompareModule() {
  if (!compareModPromise) {
    compareModPromise = import('../core/compare-versions.ts');
  }
  return compareModPromise;
}

if (parentPort) {
  parentPort.on('message', async (msg) => {
    const { id, left, right, options } = msg;
    try {
      const { compareVersions } = await loadCompareModule();
      const leftBytes = left instanceof Uint8Array ? left : new Uint8Array(left);
      const rightBytes = right instanceof Uint8Array ? right : new Uint8Array(right);
      const result = await compareVersions(leftBytes, rightBytes, options);
      parentPort.postMessage({ id, result });
    } catch (error) {
      parentPort.postMessage({
        id,
        error: error instanceof Error ? error.message : String(error),
      });
    }
  });
}
