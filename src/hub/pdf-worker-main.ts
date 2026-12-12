/**
 * Worker thread body for R6c clean PDF export.
 * Runs `@stll/folio-core` `exportDocxToPdf` and the three R6c verification guards off the hub's
 * HTTP/WebSocket event loop so the window stays responsive while PDF export runs. Loaded lazily
 * on first PDF export only.
 *
 * Started either through `pdf-worker.mjs` (source checkout: registers tsx first) or as the
 * prebuilt `dist/pdf-worker.mjs` bundle next to `dist/hub.mjs` (no tsx; see scripts/build-server.mjs).
 */
import { parentPort } from 'node:worker_threads';

let pdfModPromise: Promise<typeof import('../core/export-pdf')> | null = null;
function loadPdfModule() {
  if (!pdfModPromise) {
    pdfModPromise = import('../core/export-pdf');
  }
  return pdfModPromise;
}

if (parentPort) {
  const port = parentPort;
  port.on('message', async (msg) => {
    const { id, cleanDocxBytes, options } = msg;
    try {
      const { exportCleanDocxToPdf } = await loadPdfModule();
      const bytes = cleanDocxBytes instanceof Uint8Array ? cleanDocxBytes : new Uint8Array(cleanDocxBytes);
      const result = await exportCleanDocxToPdf(bytes, options ?? {});
      port.postMessage({ id, result });
    } catch (error) {
      port.postMessage({
        id,
        error: error instanceof Error ? error.message : String(error),
      });
    }
  });
}
