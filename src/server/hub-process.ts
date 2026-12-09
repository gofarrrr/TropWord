import { spawn, type ChildProcess } from 'node:child_process';
import { fileURLToPath } from 'node:url';

export interface SpawnedHub {
  child: ChildProcess;
  port: number;
  origin: string;
  output: () => string;
  stop: () => Promise<void>;
}

const serverEntry = fileURLToPath(new URL('../../server.ts', import.meta.url));

/** Starts the real `server.ts` as a child process (test helper). */
export async function spawnHubProcess(
  args: string[],
  options: { cwd: string; env?: Record<string, string> },
): Promise<SpawnedHub> {
  const child = spawn(
    process.execPath,
    ['--import', import.meta.resolve('tsx'), serverEntry, ...args],
    { cwd: options.cwd, env: { ...process.env, ...options.env }, stdio: ['ignore', 'pipe', 'pipe'] },
  );
  let output = '';
  child.stdout!.on('data', (chunk) => { output += chunk; });
  child.stderr!.on('data', (chunk) => { output += chunk; });
  const exited = new Promise<void>((resolve) => {
    child.once('exit', () => resolve());
  });
  const port = await new Promise<number>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(`Hub nie wystartował w 30 s:\n${output}`)), 30_000);
    const check = () => {
      const match = output.match(/Listening on http:\/\/(?:127\.0\.0\.1|\[::1\]):(\d+)/);
      if (match) {
        clearTimeout(timer);
        resolve(Number(match[1]));
      }
    };
    child.stdout!.on('data', check);
    child.once('exit', (code) => {
      clearTimeout(timer);
      reject(new Error(`Hub zakończył się kodem ${code}:\n${output}`));
    });
  });
  return {
    child,
    port,
    origin: `http://127.0.0.1:${port}`,
    output: () => output,
    stop: async () => {
      if (child.exitCode === null && child.signalCode === null) child.kill('SIGTERM');
      await Promise.race([exited, new Promise((resolve) => setTimeout(resolve, 10_000))]);
      if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL');
      await exited;
    },
  };
}
