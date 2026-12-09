/**
 * Opt-in external OOXML oracle hook for `wordcraft-cli validate --json` (Round R-TC).
 *
 * Disabled by default. Set `LEX_WORDCRAFT_CLI=/path/to/wordcraft-cli` to activate validation
 * of exported .docx packages against WordCraft's 58 structural OOXML rules (MIT/Apache-2.0).
 * Runs with `WORDCRAFT_NO_PREFS=1` so the CLI never reads or writes user preference files.
 */
import { execFile } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

export interface WordcraftValidationResult {
  passed: boolean;
  exitCode: number;
  stdout: string;
  stderr: string;
  parsed?: unknown;
}

/** Returns the configured path to `wordcraft-cli` when `LEX_WORDCRAFT_CLI` is set and executable. */
export function getWordcraftCliPath(): string | null {
  const configured = process.env.LEX_WORDCRAFT_CLI?.trim();
  if (!configured) return null;
  if (!fs.existsSync(configured)) {
    throw new Error(`LEX_WORDCRAFT_CLI wskazuje nieistniejący plik: ${configured}`);
  }
  return configured;
}

/**
 * Validates a `.docx` buffer using `<LEX_WORDCRAFT_CLI> validate <file> --json`.
 * Never modifies the repository; writes only to a temporary directory cleaned up in `finally`.
 */
export async function validateWithWordcraft(
  docxBytes: Uint8Array,
  label = 'output',
  cliPath?: string,
): Promise<WordcraftValidationResult> {
  const bin = cliPath ?? getWordcraftCliPath();
  if (!bin) {
    throw new Error('LEX_WORDCRAFT_CLI nie jest ustawione.');
  }
  const safeName = label.replace(/[^a-zA-Z0-9._-]/g, '_');
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-wordcraft-oracle-'));
  const filePath = path.join(tmpDir, `${safeName}.docx`);
  try {
    fs.writeFileSync(filePath, docxBytes);
    try {
      const { stdout, stderr } = await execFileAsync(bin, ['validate', filePath, '--json'], {
        env: { ...process.env, WORDCRAFT_NO_PREFS: '1' },
        timeout: 30_000,
        maxBuffer: 10 * 1024 * 1024,
      });
      let parsed: unknown;
      try {
        parsed = JSON.parse(stdout);
      } catch {
        parsed = undefined;
      }
      return { passed: true, exitCode: 0, stdout, stderr, parsed };
    } catch (error) {
      const err = error as { code?: number | string; stdout?: string; stderr?: string };
      const stdout = typeof err.stdout === 'string' ? err.stdout : '';
      const stderr = typeof err.stderr === 'string' ? err.stderr : '';
      let parsed: unknown;
      try {
        parsed = stdout ? JSON.parse(stdout) : undefined;
      } catch {
        parsed = undefined;
      }
      return {
        passed: false,
        exitCode: typeof err.code === 'number' ? err.code : 1,
        stdout,
        stderr,
        parsed,
      };
    }
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
}
