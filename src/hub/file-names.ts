/**
 * File names of uploaded documents (AUDYT A18) and of derived artifacts (AUDYT A26).
 */

/** Characters that are unsafe in a path or misleading in a file list: controls, bidi/zero-width marks, Windows-reserved. */
const UNSAFE_NAME_CHARS = /[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u2028\u2029\u202a-\u202e\u2066-\u2069\ufeff<>:"|?*]/g;
export const MAX_FILE_NAME_BYTES = 200;

/**
 * Returns the name under which an upload is stored: Unicode kept (NFC), directory parts dropped
 * (both `/` and `\`), only unsafe characters replaced by `_`. Throws a Polish sentence for a name
 * that cannot be a .docx name.
 */
export function sanitizeUploadFileName(input: string): string {
  const lastSegment = input.normalize('NFC').split(/[\\/]/).pop() ?? '';
  const name = lastSegment.replace(UNSAFE_NAME_CHARS, '_').trim();
  if (!name.toLowerCase().endsWith('.docx')) {
    throw new Error('Obsługiwane są wyłącznie pliki w formacie .docx.');
  }
  if (name.slice(0, -'.docx'.length).trim() === '') {
    throw new Error('Nazwa pliku „.docx” nie ma części przed rozszerzeniem.');
  }
  const device = name.split('.')[0].trim().match(/^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i);
  if (device) {
    throw new Error(
      `Nazwa pliku „${name}” zaczyna się od nazwy urządzenia systemu Windows „${device[1]}”; nie zapisano pliku. Zmień nazwę.`
    );
  }
  const bytes = Buffer.byteLength(name);
  if (bytes > MAX_FILE_NAME_BYTES) {
    throw new Error(`Nazwa pliku ma ${bytes} bajtów (UTF-8); limit to ${MAX_FILE_NAME_BYTES} bajtów.`);
  }
  return name;
}

const DERIVED_ENDINGS: Array<{ ending: string; role: string }> = [
  { ending: '.asystent.docx', role: 'kopię roboczą edytora' },
  { ending: '.klient.docx', role: 'wersję ze śledzonymi zmianami dla drugiej strony' },
  { ending: '.final.docx', role: 'wersję czystą do podpisu' },
  { ending: '.redline.docx', role: 'porównanie wersji (redline)' },
  { ending: '.final.pdf', role: 'PDF wersji czystej' },
];

/** The derived-artifact ending of a file name (case-insensitive), or undefined for an original. */
export function derivedArtifactEnding(fileName: string): { actual: string; stem: string; role: string } | undefined {
  const lower = fileName.toLowerCase();
  for (const { ending, role } of DERIVED_ENDINGS) {
    if (lower.endsWith(ending)) {
      return { actual: fileName.slice(fileName.length - ending.length), stem: fileName.slice(0, fileName.length - ending.length), role };
    }
  }
  return undefined;
}

export function isDerivedArtifactName(fileName: string): boolean {
  return derivedArtifactEnding(fileName) !== undefined;
}

/** `Content-Disposition: attachment` with an ASCII fallback and the exact name in RFC 5987 form. */
export function attachmentDisposition(fileName: string): string {
  const ascii = fileName.replace(/[^\x20-\x7e]/g, '_').replace(/["\\]/g, '_');
  const encoded = encodeURIComponent(fileName).replace(/['()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
  return `attachment; filename="${ascii}"; filename*=UTF-8''${encoded}`;
}
