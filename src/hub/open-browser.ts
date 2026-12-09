import { spawn } from 'node:child_process';

/** Command that opens `url` in the default browser on the given platform. */
export function browserOpenCommand(platform: NodeJS.Platform, url: string): { command: string; args: string[] } {
  if (platform === 'darwin') return { command: 'open', args: [url] };
  if (platform === 'win32') return { command: 'cmd', args: ['/c', 'start', '""', url.replace(/&/g, '^&')] };
  return { command: 'xdg-open', args: [url] };
}

/** Best effort: a missing opener only means the user copies the printed URL. */
export function openInBrowser(url: string): void {
  const { command, args } = browserOpenCommand(process.platform, url);
  try {
    const child = spawn(command, args, { stdio: 'ignore', detached: true });
    child.on('error', () => undefined);
    child.unref();
  } catch {
    // Printed URL remains the fallback.
  }
}
