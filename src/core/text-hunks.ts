/**
 * R5b: the smallest replacements that turn `before` into `after` (Myers' diff by character, grouped into hunks).
 * Each hunk replaces before[start, end) with `text`; hunks are in order and do not overlap. Used to give folio the
 * typography of a paragraph as small replacements, so a replacement never spans text it does not change.
 */
export interface TextHunk {
  start: number;
  end: number;
  text: string;
}

export function textHunks(before: string, after: string): TextHunk[] {
  const n = before.length;
  const m = after.length;
  const max = n + m;
  const offset = max + 1;
  const v = new Int32Array(2 * max + 3);
  const trace: Int32Array[] = [];
  let found = false;
  for (let d = 0; d <= max && !found; d++) {
    trace.push(v.slice());
    for (let k = -d; k <= d; k += 2) {
      let x = k === -d || (k !== d && v[offset + k - 1] < v[offset + k + 1]) ? v[offset + k + 1] : v[offset + k - 1] + 1;
      let y = x - k;
      while (x < n && y < m && before[x] === after[y]) {
        x++;
        y++;
      }
      v[offset + k] = x;
      if (x >= n && y >= m) {
        found = true;
        break;
      }
    }
  }
  // Walk back: every step is a deletion from `before` or an insertion from `after`, between runs of equal characters.
  const ops: Array<{ kind: 'eq' | 'del' | 'ins'; x: number; y: number }> = [];
  let x = n;
  let y = m;
  for (let d = trace.length - 1; d >= 0 && (x > 0 || y > 0); d--) {
    const vd = trace[d];
    const k = x - y;
    const down = k === -d || (k !== d && vd[offset + k - 1] < vd[offset + k + 1]);
    const prevK = down ? k + 1 : k - 1;
    const prevX = d === 0 ? 0 : vd[offset + prevK];
    const prevY = d === 0 ? 0 : prevX - prevK;
    while (x > prevX && y > prevY) {
      ops.push({ kind: 'eq', x: --x, y: --y });
    }
    if (d === 0) break;
    if (down) ops.push({ kind: 'ins', x, y: --y });
    else ops.push({ kind: 'del', x: --x, y });
  }
  ops.reverse();
  const hunks: TextHunk[] = [];
  let current: TextHunk | null = null;
  for (const op of ops) {
    if (op.kind === 'eq') {
      if (current) hunks.push(current);
      current = null;
      continue;
    }
    current ??= { start: op.x, end: op.x, text: '' };
    if (op.kind === 'del') current.end = op.x + 1;
    else current.text += after[op.y];
  }
  if (current) hunks.push(current);
  return hunks;
}

/** Applies hunks made by {@link textHunks}; `applyHunks(a, textHunks(a, b)) === b`. */
export function applyHunks(before: string, hunks: readonly TextHunk[]): string {
  let out = '';
  let at = 0;
  for (const hunk of hunks) {
    out += before.slice(at, hunk.start) + hunk.text;
    at = hunk.end;
  }
  return out + before.slice(at);
}
