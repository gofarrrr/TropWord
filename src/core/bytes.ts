/**
 * R5b: byte-for-byte equality without a callback per byte (`a.every(...)` calls a function for each of the ~900 000
 * bytes of a large document part; this loop is the same comparison, an order of magnitude faster).
 */
export function equalBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a === b) return true;
  if (a.byteLength !== b.byteLength) return false;
  for (let i = 0; i < a.byteLength; i++) if (a[i] !== b[i]) return false;
  return true;
}
