/**
 * Worker thread entry for R6c clean PDF export.
 * Runs `@stll/folio-core` `exportDocxToPdf` and the three R6c verification guards off the hub's
 * HTTP/WebSocket event loop so the window stays responsive while PDF export runs. Loaded lazily
 * on first PDF export only.
 */
import { parentPort } from 'node:worker_threads';
import { register } from 'tsx/esm/api';

register();

let pdfModPromise = null;
function loadPdfModule() {
  if (!pdfModPromise) {
    pdfModPromise = import('../core/export-pdf.ts');
  }
  return pdfModPromise;
}

if (parentPort) {
  parentPort.on('message', async (msg) => {
    const { id, cleanDocxBytes, options } = msg;
    try {
      const { exportCleanDocxToPdf } = await loadPdfModule();
      const bytes = cleanDocxBytes instanceof Uint8Array ? cleanDocxBytes : new Uint8Array(cleanDocxBytes);
      const result = await exportCleanDocxToPdf(bytes, options ?? {});
      parentPort.postMessage({ id, result });
    } catch (error) {
      parentPort.postMessage({
        id,
        error: error instanceof Error ? error.message : String(error),
      });
    }
  });
}
