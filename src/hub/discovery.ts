/**
 * Hub discovery files (BEZ-04, BEZ-07).
 *
 * A running hub writes `hub-<port>.json` into a per-user state directory (mode 0700, file mode 0600).
 * The directory is never served over HTTP and never lies inside the workspace. The MCP stdio server
 * reads these files, so it finds a hub from any working directory.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

export interface HubDescriptor {
  port: number;
  token: string;
  pid: number;
  workspace: string;
  author: string;
  /** Loopback address the hub listens on (default 127.0.0.1). */
  host?: string;
  startedAt: string;
}

export function hubStateDir(env: NodeJS.ProcessEnv = process.env): string {
  const override = env.LEX_HUB_STATE_DIR?.trim();
  return path.resolve(override || path.join(os.homedir(), '.lex-docx-mcp'));
}

const isPosix = process.platform !== 'win32';

/** Creates the state directory (0700) and refuses a directory another user could write to. */
export function ensureStateDir(dir: string): void {
  fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
  assertStateDirTrusted(dir);
  if (isPosix) fs.chmodSync(dir, 0o700);
}

function assertStateDirTrusted(dir: string): void {
  if (!isPosix) return;
  const stat = fs.statSync(dir);
  if (typeof process.getuid === 'function' && stat.uid !== process.getuid()) {
    throw new Error(`Katalog stanu huba „${dir}” należy do innego użytkownika; odmowa użycia.`);
  }
}

function descriptorPath(dir: string, port: number): string {
  return path.join(dir, `hub-${port}.json`);
}

/** Atomically writes `hub-<port>.json` with mode 0600 and returns its path. */
export function writeHubDescriptor(descriptor: HubDescriptor, dir = hubStateDir()): string {
  ensureStateDir(dir);
  const target = descriptorPath(dir, descriptor.port);
  const tmp = `${target}.tmp.${process.pid}`;
  fs.writeFileSync(tmp, JSON.stringify(descriptor), { mode: 0o600 });
  if (isPosix) fs.chmodSync(tmp, 0o600);
  fs.renameSync(tmp, target);
  return target;
}

/** Removes the descriptor, but only when it still belongs to `pid` (a newer hub may reuse the port). */
export function removeHubDescriptor(port: number, pid: number, dir = hubStateDir()): void {
  const target = descriptorPath(dir, port);
  try {
    const current = JSON.parse(fs.readFileSync(target, 'utf8')) as Partial<HubDescriptor>;
    if (current.pid !== pid) return;
    fs.unlinkSync(target);
  } catch {
    // Already gone or unreadable: nothing to remove.
  }
}

function isDescriptor(value: unknown): value is HubDescriptor {
  const d = value as Partial<HubDescriptor> | null;
  return !!d && typeof d === 'object' && Number.isInteger(d.port) && (d.port as number) > 0 &&
    typeof d.token === 'string' && d.token.length > 0 && Number.isInteger(d.pid);
}

function processAlive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === 'EPERM';
  }
}

/** Lists descriptors of hubs whose process still exists, newest first. Stale files are deleted. */
export function listHubDescriptors(dir = hubStateDir()): HubDescriptor[] {
  let names: string[];
  try {
    assertStateDirTrusted(dir);
    names = fs.readdirSync(dir).filter((name) => /^hub-\d+\.json$/.test(name));
  } catch {
    return [];
  }
  const found: HubDescriptor[] = [];
  for (const name of names) {
    const file = path.join(dir, name);
    try {
      const stat = fs.statSync(file);
      if (isPosix && (stat.mode & 0o077) !== 0) continue;
      const parsed: unknown = JSON.parse(fs.readFileSync(file, 'utf8'));
      if (!isDescriptor(parsed)) continue;
      if (!processAlive(parsed.pid)) {
        fs.unlinkSync(file);
        continue;
      }
      found.push(parsed);
    } catch {
      // Unreadable descriptor: ignore it, never serve or print its contents.
    }
  }
  return found.sort((a, b) => String(b.startedAt).localeCompare(String(a.startedAt)));
}
