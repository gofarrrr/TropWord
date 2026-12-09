/**
 * Konwersja do PDF w LibreOffice dla testow. `npm test` uruchamia pliki testow rownolegle, a kilka procesow soffice
 * naraz (nawet z osobnymi profilami) potrafi sie wzajemnie przeciazyc i przekroczyc limit czasu; pojedynczo te same
 * konwersje przechodza. Dlatego: jedna konwersja naraz w calej maszynie (blokada w katalogu tymczasowym, wspolna dla
 * procesow testowych), jeden profil na proces testowy (pierwszy start z nowym profilem trwa dziesiatki sekund) i jedna ponowna proba ze swiezym profilem po niepowodzeniu.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';

const MAC_SOFFICE = '/Applications/LibreOffice.app/Contents/MacOS/soffice';
export const SOFFICE = process.env.LEX_SOFFICE ?? (fs.existsSync(MAC_SOFFICE) ? MAC_SOFFICE : 'soffice');

const lockDir = path.join(os.tmpdir(), 'lexdocx-soffice.lock');
const staleAfterMs = 5 * 60_000;

function sleep(ms: number): void {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
}

/** Takes the lock if nobody holds it (a lock older than five minutes is a dead process's and is taken over). */
export function tryAcquireSofficeLock(dir = lockDir): boolean {
  try {
    fs.mkdirSync(dir);
    return true;
  } catch {
    try {
      if (Date.now() - fs.statSync(dir).mtimeMs > staleAfterMs) {
        fs.rmSync(dir, { recursive: true, force: true });
        fs.mkdirSync(dir);
        return true;
      }
    } catch {
      // The holder released it between the two calls: the next attempt takes it.
    }
    return false;
  }
}

export function releaseSofficeLock(dir = lockDir): void {
  fs.rmSync(dir, { recursive: true, force: true });
}

// The first start of LibreOffice with a new profile takes tens of seconds, so a process of tests keeps one profile for all its
// conversions (they never overlap: the lock above) and takes a fresh one only after a failure.
let profile: string | null = null;
process.on('exit', () => {
  if (profile) fs.rmSync(profile, { recursive: true, force: true });
});

function freshProfile(): string {
  if (profile) fs.rmSync(profile, { recursive: true, force: true });
  profile = fs.mkdtempSync(path.join(os.tmpdir(), `lexdocx-lo-profile-${process.pid}-`));
  return profile;
}

/** Converts the file to PDF in `outDir`; returns the exit status and the messages of the last attempt. */
export function convertToPdf(file: string, outDir: string): { status: number | null; stderr: string } {
  const started = Date.now();
  while (!tryAcquireSofficeLock()) {
    if (Date.now() - started > 10 * 60_000) return { status: null, stderr: 'LibreOffice: nie doczekano się na zwolnienie blokady konwersji (10 minut).' };
    sleep(250);
  }
  try {
    let last = { status: null as number | null, stderr: '' };
    for (let attempt = 0; attempt < 2; attempt += 1) {
      const dir = attempt === 0 && profile ? profile : freshProfile();
      const converted = spawnSync(SOFFICE, [
        '--headless', '--norestore', `-env:UserInstallation=file://${dir}`, '--convert-to', 'pdf', '--outdir', outDir, file,
      ], { timeout: 120_000 });
      last = { status: converted.status, stderr: converted.stderr?.toString() ?? '' };
      if (last.status === 0) break;
    }
    return last;
  } finally {
    releaseSofficeLock();
  }
}
