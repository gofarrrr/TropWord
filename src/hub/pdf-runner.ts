/**
 * Lazy worker-thread runner for R6c clean PDF export (`exportCleanDocxToPdf`).
 *
 * Mirrors `compare-runner.ts` (R6b / R6b-B): keeps folio headless layout + PDF generation +
 * three-guard verification off the hub's main event loop, enforces a 60 s timeout, terminates
 * cleanly on shutdown, and never leaks raw worker/runtime errors to the lawyer.
 */
import { Worker } from 'node:worker_threads';
import type { ExportPdfCoreOptions, PdfCoreResult } from '../core/export-pdf';

export const DEFAULT_PDF_TIMEOUT_MS = 60_000;
export const PDF_WORKER_ERROR_MESSAGE =
  'Wystąpił wewnętrzny błąd silnika eksportu PDF. Spróbuj ponownie.';
export const PDF_WORKER_TIMEOUT_MESSAGE =
  'Eksport PDF przekroczył limit czasu i został przerwany. Spróbuj ponownie.';
export const PDF_WORKER_SHUTDOWN_MESSAGE =
  'Eksport PDF został przerwany podczas zamykania Huba.';

export type PdfWorkerFactory = () => Worker;

interface PendingPdfJob {
  worker: Worker;
  timer: ReturnType<typeof setTimeout>;
  resolve: (result: PdfCoreResult) => void;
}

let worker: Worker | null = null;
let nextId = 1;
const pending = new Map<number, PendingPdfJob>();
let customWorkerFactory: PdfWorkerFactory | null = null;
let customTimeoutMs: number | null = null;

export function hasPdfWorker(): boolean {
  return worker !== null;
}

export function setPdfWorkerFactoryForTests(factory: PdfWorkerFactory | null): void {
  customWorkerFactory = factory;
}

export function setPdfTimeoutMsForTests(ms: number | null): void {
  customTimeoutMs = ms;
}

function failJobsForWorker(instance: Worker, reason: string): void {
  for (const [id, job] of pending) {
    if (job.worker !== instance) continue;
    pending.delete(id);
    clearTimeout(job.timer);
    job.resolve({
      ok: false,
      code: 'pdf_engine_failed',
      reason,
    });
  }
}

function createWorkerInstance(): Worker {
  if (customWorkerFactory) return customWorkerFactory();
  return new Worker(new URL('./pdf-worker.mjs', import.meta.url));
}

function getWorker(): Worker {
  if (worker) return worker;
  const instance = createWorkerInstance();
  instance.on('message', (msg: { id: number; result?: PdfCoreResult; error?: string }) => {
    const job = pending.get(msg.id);
    if (!job || job.worker !== instance) return;
    pending.delete(msg.id);
    clearTimeout(job.timer);
    if (worker === instance && [...pending.values()].every((p) => p.worker !== instance)) {
      instance.unref();
    }
    if (msg.error !== undefined || !msg.result) {
      job.resolve({
        ok: false,
        code: 'pdf_engine_failed',
        reason: PDF_WORKER_ERROR_MESSAGE,
      });
      return;
    }
    job.resolve(msg.result);
  });
  instance.on('error', () => {
    if (worker === instance) worker = null;
    failJobsForWorker(instance, PDF_WORKER_ERROR_MESSAGE);
    void instance.terminate().catch(() => undefined);
  });
  instance.on('exit', () => {
    if (worker === instance) worker = null;
    failJobsForWorker(instance, PDF_WORKER_ERROR_MESSAGE);
  });
  instance.unref();
  worker = instance;
  return instance;
}

export async function runPdfExportInWorker(
  cleanDocxBytes: Uint8Array,
  options: ExportPdfCoreOptions = {},
): Promise<PdfCoreResult> {
  let instance: Worker;
  try {
    instance = getWorker();
  } catch {
    return {
      ok: false,
      code: 'pdf_engine_failed',
      reason: PDF_WORKER_ERROR_MESSAGE,
    };
  }

  const id = nextId++;
  const timeoutMs = customTimeoutMs ?? DEFAULT_PDF_TIMEOUT_MS;
  instance.ref();

  return new Promise<PdfCoreResult>((resolve) => {
    const timer = setTimeout(() => {
      const job = pending.get(id);
      if (!job) return;
      pending.delete(id);
      if (worker === instance) worker = null;
      failJobsForWorker(instance, PDF_WORKER_TIMEOUT_MESSAGE);
      void instance.terminate().catch(() => undefined);
      resolve({
        ok: false,
        code: 'pdf_engine_failed',
        reason: PDF_WORKER_TIMEOUT_MESSAGE,
      });
    }, timeoutMs);

    pending.set(id, { worker: instance, timer, resolve });
    try {
      instance.postMessage({ id, cleanDocxBytes, options });
    } catch {
      pending.delete(id);
      clearTimeout(timer);
      if (worker === instance) worker = null;
      failJobsForWorker(instance, PDF_WORKER_ERROR_MESSAGE);
      void instance.terminate().catch(() => undefined);
      resolve({
        ok: false,
        code: 'pdf_engine_failed',
        reason: PDF_WORKER_ERROR_MESSAGE,
      });
    }
  });
}

export async function terminatePdfWorker(): Promise<void> {
  const current = worker;
  worker = null;
  if (current) {
    failJobsForWorker(current, PDF_WORKER_SHUTDOWN_MESSAGE);
    await current.terminate().catch(() => undefined);
  }
  for (const [id, job] of pending) {
    pending.delete(id);
    clearTimeout(job.timer);
    job.resolve({
      ok: false,
      code: 'pdf_engine_failed',
      reason: PDF_WORKER_SHUTDOWN_MESSAGE,
    });
  }
}
