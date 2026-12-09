import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { releaseSofficeLock, tryAcquireSofficeLock } from './soffice';

test('R4b only one LibreOffice conversion at a time: a held lock is not given again, a released one is, a dead process\'s one is taken over', () => {
  const dir = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'lex-lock-test-')), 'soffice.lock');
  try {
    assert.equal(tryAcquireSofficeLock(dir), true);
    assert.equal(tryAcquireSofficeLock(dir), false, 'held');
    releaseSofficeLock(dir);
    assert.equal(tryAcquireSofficeLock(dir), true, 'released');
    const old = new Date(Date.now() - 10 * 60_000);
    fs.utimesSync(dir, old, old);
    assert.equal(tryAcquireSofficeLock(dir), true, 'older than five minutes: taken over');
  } finally {
    fs.rmSync(path.dirname(dir), { recursive: true, force: true });
  }
});
