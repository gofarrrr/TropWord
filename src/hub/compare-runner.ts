/**
 * Lazy worker-thread runner for `compareVersions` (R6b / R6b-B).
 *
 * Keeps Docxodus WASM off the hub's main event loop so HTTP requests, WebSockets, and editor saves
 * stay responsive while a comparison runs (~5 s on large documents), loads nothing until the first
 * comparison runs, enforces a 120 s timeout, terminates cleanly on shutdown, and never leaks raw
 * worker/runtime errors to the lawyer.
 */
import { Worker } from 'node:worker_threads';
import type { CompareVersionsOptions, CompareVersionsResult } from '../core/compare-versions';

export const DEFAULT_COMPARE_TIMEOUT_MS = 120_000;
export const COMPARE_WORKER_ERROR_MESSAGE =
  'Wystąpił wewnętrzny błąd silnika porównywania wersji. Spróbuj ponownie.';
export const COMPARE_WORKER_TIMEOUT_MESSAGE =
  'Porównanie wersji przekroczyło limit czasu i zostało przerwane. Spróbuj ponownie.';
export const COMPARE_WORKER_SHUTDOWN_MESSAGE =
  'Porównanie wersji zostało przerwane podczas zamykania Huba.';

export type CompareWorkerFactory = () => Worker;

interface PendingJob {
  worker: Worker;
  timer: ReturnType<typeof setTimeout>;
  resolve: (result: CompareVersionsResult) => void;
}

let worker: Worker | null = null;
let nextId = 1;
const pending = new Map<number, PendingJob>();
let customWorkerFactory: CompareWorkerFactory | null = null;
let customTimeoutMs: number | null = null;

export function hasCompareWorker(): boolean {
  return worker !== null;
}

export function setCompareWorkerFactoryForTests(factory: CompareWorkerFactory | null): void {
  customWorkerFactory = factory;
}

export function setCompareTimeoutMsForTests(ms: number | null): void {
  customTimeoutMs = ms;
}

function failJobsForWorker(instance: Worker, reason: string): void {
  for (const [id, job] of pending) {
    if (job.worker !== instance) continue;
    pending.delete(id);
    clearTimeout(job.timer);
    job.resolve({
      ok: false,
      code: 'compare_engine_failed',
      reason,
    });
  }
}

function createWorkerInstance(): Worker {
  if (customWorkerFactory) return customWorkerFactory();
  return new Worker(new URL('./compare-worker.mjs', import.meta.url));
}

function getWorker(): Worker {
  if (worker) return worker;
  const instance = createWorkerInstance();
  instance.on('message', (msg: { id: number; result?: CompareVersionsResult; error?: string }) => {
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
        code: 'compare_engine_failed',
        reason: COMPARE_WORKER_ERROR_MESSAGE,
      });
      return;
    }
    job.resolve(msg.result);
  });
  instance.on('error', () => {
    if (worker === instance) worker = null;
    failJobsForWorker(instance, COMPARE_WORKER_ERROR_MESSAGE);
    void instance.terminate().catch(() => undefined);
  });
  instance.on('exit', () => {
    if (worker === instance) worker = null;
    failJobsForWorker(instance, COMPARE_WORKER_ERROR_MESSAGE);
  });
  instance.unref();
  worker = instance;
  return instance;
}

export async function runCompareInWorker(
  left: Uint8Array,
  right: Uint8Array,
  options: CompareVersionsOptions,
): Promise<CompareVersionsResult> {
  let instance: Worker;
  try {
    instance = getWorker();
  } catch {
    return {
      ok: false,
      code: 'compare_engine_failed',
      reason: COMPARE_WORKER_ERROR_MESSAGE,
    };
  }

  const id = nextId++;
  const timeoutMs = customTimeoutMs ?? DEFAULT_COMPARE_TIMEOUT_MS;
  instance.ref();

  return new Promise<CompareVersionsResult>((resolve) => {
    const timer = setTimeout(() => {
      const job = pending.get(id);
      if (!job) return;
      pending.delete(id);
      if (worker === instance) worker = null;
      // Fail any other jobs queued on this hung worker before terminating it.
      failJobsForWorker(instance, COMPARE_WORKER_ERROR_MESSAGE);
      void instance.terminate().catch(() => undefined);
      resolve({
        ok: false,
        code: 'compare_engine_failed',
        reason: COMPARE_WORKER_TIMEOUT_MESSAGE,
      });
    }, timeoutMs);

    pending.set(id, { worker: instance, timer, resolve });
    try {
      instance.postMessage({ id, left, right, options });
    } catch {
      pending.delete(id);
      clearTimeout(timer);
      if (worker === instance) worker = null;
      failJobsForWorker(instance, COMPARE_WORKER_ERROR_MESSAGE);
      void instance.terminate().catch(() => undefined);
      resolve({
        ok: false,
        code: 'compare_engine_failed',
        reason: COMPARE_WORKER_ERROR_MESSAGE,
      });
    }
  });
}

export async function terminateCompareWorker(): Promise<void> {
  const current = worker;
  worker = null;
  if (current) {
    failJobsForWorker(current, COMPARE_WORKER_SHUTDOWN_MESSAGE);
    await current.terminate().catch(() => undefined);
  }
  // Fail any stragglers from previous instances just in case.
  for (const [id, job] of pending) {
    pending.delete(id);
    clearTimeout(job.timer);
    job.resolve({
      ok: false,
      code: 'compare_engine_failed',
      reason: COMPARE_WORKER_SHUTDOWN_MESSAGE,
    });
  }
}
