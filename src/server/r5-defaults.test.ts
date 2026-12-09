/**
 * R5: folio is the default engine and the default window; the old engine and the sheet window stay selectable by the flag.
 * The flags are read from the environment of the process, so the test clears them for the duration of one hub.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createServer, uiFromEnvironment } from '../../server';
import { engineFromEnvironment } from '../core/engine-registry';

async function bootOf(t: TestContext, options: { engine?: 'ooxml' | 'folio'; ui?: 'sheet' | 'folio' }) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r5-'));
  const token = 'b'.repeat(64);
  const { server, close, issueLaunchToken } = await createServer({ workspace, token, port: 0, serveUi: false, ...options });
  t.after(async () => {
    await close();
    await fs.rm(workspace, { recursive: true, force: true });
  });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const response = await fetch(origin + '/api/auth/exchange', {
    method: 'POST',
    headers: { Origin: origin, 'Content-Type': 'application/json' },
    body: JSON.stringify({ token: issueLaunchToken() }),
  });
  assert.equal(response.status, 200);
  return (await response.json()) as { ui: string; engine: string };
}

async function withoutFlags<T>(body: () => Promise<T>): Promise<T> {
  const saved = { engine: process.env.LEXDOCX_ENGINE, ui: process.env.LEXDOCX_UI };
  delete process.env.LEXDOCX_ENGINE;
  delete process.env.LEXDOCX_UI;
  try {
    return await body();
  } finally {
    if (saved.engine !== undefined) process.env.LEXDOCX_ENGINE = saved.engine;
    if (saved.ui !== undefined) process.env.LEXDOCX_UI = saved.ui;
  }
}

test('R5 without any flag the hub runs the folio engine and shows the folio window', async (t) => {
  const boot = await withoutFlags(() => bootOf(t, {}));
  assert.deepEqual({ ui: boot.ui, engine: boot.engine }, { ui: 'folio', engine: 'folio' });
});

test('R5 the old engine and the sheet window are still chosen by name', async (t) => {
  const boot = await withoutFlags(() => bootOf(t, { engine: 'ooxml', ui: 'sheet' }));
  assert.deepEqual({ ui: boot.ui, engine: boot.engine }, { ui: 'sheet', engine: 'ooxml' });
  assert.equal(uiFromEnvironment(''), 'folio');
  assert.equal(uiFromEnvironment(' sheet '), 'sheet');
  assert.equal(uiFromEnvironment('folio'), 'folio');
  assert.throws(() => uiFromEnvironment('word'), /Nieznany interfejs „word” w LEXDOCX_UI\. Dostępne: sheet, folio\./);
  assert.equal(engineFromEnvironment(''), 'folio');
  assert.equal(engineFromEnvironment('ooxml'), 'ooxml');
});
