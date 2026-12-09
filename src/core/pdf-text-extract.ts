/**
 * Pure-JS PDF text and bounding-box extractor (zero external dependencies; uses node:zlib only).
 *
 * Parses PDF indirect objects, page trees, FlateDecode content streams, ToUnicode CMaps,
 * Type0 CIDFont widths/metrics and Type1/WinAnsi fonts to extract per-page Unicode text and
 * top-down bounding boxes (in PDF points) directly from PDF bytes.
 */
import zlib from 'node:zlib';

export interface PdfTextBox {
  text: string;
  /** Left edge in PDF points (origin top-left). */
  x1: number;
  /** Top edge in PDF points (origin top-left, y growing down). */
  y1: number;
  /** Right edge in PDF points. */
  x2: number;
  /** Bottom edge in PDF points. */
  y2: number;
  fontSizePt: number;
  /** True when the effective text matrix has rotation/skew. */
  rotated: boolean;
  /** 0-based emission index in the page content stream. */
  order: number;
}

export interface ExtractedPdfPage {
  /** 1-based page number. */
  pageNumber: number;
  widthPt: number;
  heightPt: number;
  text: string;
  items: PdfTextBox[];
}

export interface ExtractedPdfDocument {
  pageCount: number;
  pages: ExtractedPdfPage[];
}

// ---------------------------------------------------------------------------
// Low-level PDF value representation & parser
// ---------------------------------------------------------------------------

interface PdfRef {
  kind: 'ref';
  num: number;
  gen: number;
}

interface PdfName {
  kind: 'name';
  value: string;
}

interface PdfDict {
  kind: 'dict';
  entries: Map<string, PdfValue>;
}

interface PdfStream {
  kind: 'stream';
  dict: PdfDict;
  rawData: Uint8Array;
}

type PdfValue =
  | null
  | boolean
  | number
  | string
  | PdfRef
  | PdfName
  | PdfValue[]
  | PdfDict
  | PdfStream;

interface PdfObjectStore {
  objects: Map<number, PdfValue>;
  trailer: PdfDict | null;
}

const isWs = (b: number): boolean =>
  b === 0x00 || b === 0x09 || b === 0x0a || b === 0x0c || b === 0x0d || b === 0x20;

const isDelim = (b: number): boolean =>
  b === 0x28 || b === 0x29 || b === 0x3c || b === 0x3e || b === 0x5b || b === 0x5d || b === 0x7b || b === 0x7d || b === 0x2f || b === 0x25;

class ByteReader {
  readonly buf: Uint8Array;
  pos: number;
  readonly end: number;

  constructor(buf: Uint8Array, start = 0, end = buf.length) {
    this.buf = buf;
    this.pos = start;
    this.end = end;
  }

  skipWsAndComments(): void {
    while (this.pos < this.end) {
      const b = this.buf[this.pos];
      if (isWs(b)) {
        this.pos += 1;
      } else if (b === 0x25) {
        // '%' comment to end of line
        this.pos += 1;
        while (this.pos < this.end && this.buf[this.pos] !== 0x0a && this.buf[this.pos] !== 0x0d) {
          this.pos += 1;
        }
      } else {
        break;
      }
    }
  }

  peek(): number {
    return this.pos < this.end ? this.buf[this.pos] : -1;
  }

  peekAt(offset: number): number {
    const idx = this.pos + offset;
    return idx >= 0 && idx < this.end ? this.buf[idx] : -1;
  }

  readWord(): string {
    const start = this.pos;
    while (this.pos < this.end && !isWs(this.buf[this.pos]) && !isDelim(this.buf[this.pos])) {
      this.pos += 1;
    }
    return Buffer.from(this.buf.buffer, this.buf.byteOffset + start, this.pos - start).toString('latin1');
  }

  readLiteralStringBytes(): Uint8Array {
    // Assumes current byte is '('
    this.pos += 1;
    const out: number[] = [];
    let depth = 1;
    while (this.pos < this.end && depth > 0) {
      const b = this.buf[this.pos++];
      if (b === 0x5c) {
        // backslash escape
        if (this.pos >= this.end) break;
        const next = this.buf[this.pos++];
        if (next === 0x6e) out.push(0x0a); // \n
        else if (next === 0x72) out.push(0x0d); // \r
        else if (next === 0x74) out.push(0x09); // \t
        else if (next === 0x62) out.push(0x08); // \b
        else if (next === 0x66) out.push(0x0c); // \f
        else if (next === 0x0d) {
          if (this.pos < this.end && this.buf[this.pos] === 0x0a) this.pos += 1;
        } else if (next === 0x0a) {
          // line continuation
        } else if (next >= 0x30 && next <= 0x37) {
          // octal escape (1 to 3 digits)
          let oct = next - 0x30;
          for (let k = 0; k < 2 && this.pos < this.end; k += 1) {
            const d = this.buf[this.pos];
            if (d >= 0x30 && d <= 0x37) {
              oct = oct * 8 + (d - 0x30);
              this.pos += 1;
            } else {
              break;
            }
          }
          out.push(oct & 0xff);
        } else {
          out.push(next);
        }
      } else if (b === 0x28) {
        depth += 1;
        out.push(b);
      } else if (b === 0x29) {
        depth -= 1;
        if (depth > 0) out.push(b);
      } else {
        out.push(b);
      }
    }
    return new Uint8Array(out);
  }

  readHexStringBytes(): Uint8Array {
    // Assumes current byte is '<'
    this.pos += 1;
    let hex = '';
    while (this.pos < this.end) {
      const b = this.buf[this.pos++];
      if (b === 0x3e) break; // '>'
      if (!isWs(b)) hex += String.fromCharCode(b);
    }
    if (hex.length % 2 === 1) hex += '0';
    const out = new Uint8Array(hex.length / 2);
    for (let i = 0; i < out.length; i += 1) {
      out[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16) || 0;
    }
    return out;
  }

  readName(): string {
    // Assumes current byte is '/'
    this.pos += 1;
    let name = '';
    while (this.pos < this.end && !isWs(this.buf[this.pos]) && !isDelim(this.buf[this.pos])) {
      const b = this.buf[this.pos++];
      if (b === 0x23 && this.pos + 1 < this.end) {
        const hex = String.fromCharCode(this.buf[this.pos], this.buf[this.pos + 1]);
        const code = parseInt(hex, 16);
        if (!Number.isNaN(code)) {
          name += String.fromCharCode(code);
          this.pos += 2;
          continue;
        }
      }
      name += String.fromCharCode(b);
    }
    return name;
  }

  readValue(): PdfValue | undefined {
    this.skipWsAndComments();
    if (this.pos >= this.end) return undefined;
    const b = this.buf[this.pos];

    // Dict << ... >>
    if (b === 0x3c && this.peekAt(1) === 0x3c) {
      this.pos += 2;
      const entries = new Map<string, PdfValue>();
      while (this.pos < this.end) {
        this.skipWsAndComments();
        if (this.peek() === 0x3e && this.peekAt(1) === 0x3e) {
          this.pos += 2;
          break;
        }
        if (this.peek() !== 0x2f) {
          // Unexpected token inside dict: bail safely
          break;
        }
        const key = this.readName();
        const val = this.readValue();
        if (val === undefined) break;
        entries.set(key, val);
      }
      return { kind: 'dict', entries };
    }

    // Hex string <...>
    if (b === 0x3c) {
      const bytes = this.readHexStringBytes();
      return Buffer.from(bytes).toString('latin1');
    }

    // Literal string (...)
    if (b === 0x28) {
      const bytes = this.readLiteralStringBytes();
      return Buffer.from(bytes).toString('latin1');
    }

    // Array [...]
    if (b === 0x5b) {
      this.pos += 1;
      const arr: PdfValue[] = [];
      while (this.pos < this.end) {
        this.skipWsAndComments();
        if (this.peek() === 0x5d) {
          this.pos += 1;
          break;
        }
        const val = this.readValue();
        if (val === undefined) break;
        arr.push(val);
      }
      return arr;
    }

    // Name /Foo
    if (b === 0x2f) {
      return { kind: 'name', value: this.readName() };
    }

    // Unexpected closing delimiter
    if (b === 0x3e || b === 0x5d) {
      return undefined;
    }

    // Word: number, ref, true, false, null
    const savePos = this.pos;
    const word = this.readWord();
    if (word === 'true') return true;
    if (word === 'false') return false;
    if (word === 'null') return null;

    const num = Number(word);
    if (word !== '' && !Number.isNaN(num)) {
      // Check for indirect reference: "<int> <int> R"
      if (Number.isInteger(num) && num >= 0) {
        const afterFirst = this.pos;
        this.skipWsAndComments();
        const genStart = this.pos;
        const w2 = this.readWord();
        const gen = Number(w2);
        if (w2 !== '' && Number.isInteger(gen) && gen >= 0) {
          this.skipWsAndComments();
          const w3 = this.readWord();
          if (w3 === 'R') {
            return { kind: 'ref', num, gen };
          }
        }
        this.pos = afterFirst;
        void genStart;
      }
      return num;
    }

    this.pos = savePos;
    return undefined;
  }
}

const STREAM_BYTES = Buffer.from('stream', 'ascii');
const ENDSTREAM_BYTES = Buffer.from('endstream', 'ascii');
const ENDOBJ_BYTES = Buffer.from('endobj', 'ascii');

function indexOfBytes(haystack: Uint8Array, needle: Uint8Array, fromIndex: number): number {
  const buf = Buffer.from(haystack.buffer, haystack.byteOffset, haystack.byteLength);
  return buf.indexOf(needle, fromIndex);
}

function parsePdfObjects(pdfBytes: Uint8Array): PdfObjectStore {
  const buf = Buffer.from(pdfBytes.buffer, pdfBytes.byteOffset, pdfBytes.byteLength);
  const headerIdx = buf.indexOf(Buffer.from('%PDF-', 'ascii'), 0);
  if (headerIdx === -1 || headerIdx > 1024) {
    throw new Error('Brak poprawnego nagłówka %PDF-.');
  }

  const objects = new Map<number, PdfValue>();
  let trailer: PdfDict | null = null;

  const reader = new ByteReader(pdfBytes);
  reader.pos = headerIdx;

  // Scan sequentially through indirect objects and trailers without letting binary streams fool boundaries.
  while (reader.pos < reader.end) {
    reader.skipWsAndComments();
    if (reader.pos >= reader.end) break;

    const startPos = reader.pos;
    const tok1 = reader.readWord();
    if (tok1 === 'trailer') {
      const val = reader.readValue();
      if (val && typeof val === 'object' && !Array.isArray(val) && val.kind === 'dict') {
        trailer = val;
      }
      continue;
    }

    const objNum = Number(tok1);
    if (tok1 !== '' && Number.isInteger(objNum) && objNum >= 0) {
      reader.skipWsAndComments();
      const tok2 = reader.readWord();
      const genNum = Number(tok2);
      if (tok2 !== '' && Number.isInteger(genNum) && genNum >= 0) {
        reader.skipWsAndComments();
        const tok3 = reader.readWord();
        if (tok3 === 'obj') {
          const val = reader.readValue();
          reader.skipWsAndComments();

          // Check for stream following a dict
          if (
            val &&
            typeof val === 'object' &&
            !Array.isArray(val) &&
            val.kind === 'dict' &&
            reader.pos + STREAM_BYTES.length <= reader.end &&
            buf.subarray(reader.pos, reader.pos + STREAM_BYTES.length).equals(STREAM_BYTES)
          ) {
            reader.pos += STREAM_BYTES.length;
            if (reader.peek() === 0x0d && reader.peekAt(1) === 0x0a) reader.pos += 2;
            else if (reader.peek() === 0x0a || reader.peek() === 0x0d) reader.pos += 1;
            const dataStart = reader.pos;

            const lengthVal = val.entries.get('Length');
            let dataEnd: number;
            if (typeof lengthVal === 'number' && Number.isInteger(lengthVal) && lengthVal >= 0 && dataStart + lengthVal <= reader.end) {
              dataEnd = dataStart + lengthVal;
              const esPos = indexOfBytes(pdfBytes, ENDSTREAM_BYTES, dataEnd);
              reader.pos = esPos !== -1 ? esPos + ENDSTREAM_BYTES.length : dataEnd;
            } else {
              const esPos = indexOfBytes(pdfBytes, ENDSTREAM_BYTES, dataStart);
              if (esPos === -1) break;
              dataEnd = esPos;
              while (dataEnd > dataStart && (pdfBytes[dataEnd - 1] === 0x0a || pdfBytes[dataEnd - 1] === 0x0d)) {
                dataEnd -= 1;
              }
              reader.pos = esPos + ENDSTREAM_BYTES.length;
            }

            const rawData = pdfBytes.subarray(dataStart, dataEnd);
            objects.set(objNum, { kind: 'stream', dict: val, rawData });
          } else if (val !== undefined) {
            objects.set(objNum, val);
          }

          const eoPos = indexOfBytes(pdfBytes, ENDOBJ_BYTES, reader.pos);
          if (eoPos === -1) break;
          reader.pos = eoPos + ENDOBJ_BYTES.length;
          continue;
        }
      }
    }

    // Advance past unrecognized line/token
    reader.pos = startPos;
    const nextNl = buf.indexOf(0x0a, reader.pos);
    const nextCr = buf.indexOf(0x0d, reader.pos);
    let nextLine = reader.end;
    if (nextNl !== -1 && nextNl < nextLine) nextLine = nextNl + 1;
    if (nextCr !== -1 && nextCr < nextLine) nextLine = nextCr + 1;
    reader.pos = Math.max(reader.pos + 1, nextLine);
  }

  return { objects, trailer };
}

function resolve(store: PdfObjectStore, value: PdfValue | undefined): PdfValue | undefined {
  let cur = value;
  let hops = 0;
  while (cur && typeof cur === 'object' && !Array.isArray(cur) && cur.kind === 'ref' && hops < 10) {
    cur = store.objects.get(cur.num);
    hops += 1;
  }
  return cur;
}

function asDict(store: PdfObjectStore, value: PdfValue | undefined): PdfDict | null {
  const v = resolve(store, value);
  if (!v || typeof v !== 'object' || Array.isArray(v)) return null;
  if (v.kind === 'dict') return v;
  if (v.kind === 'stream') return v.dict;
  return null;
}

function asStream(store: PdfObjectStore, value: PdfValue | undefined): PdfStream | null {
  const v = resolve(store, value);
  if (v && typeof v === 'object' && !Array.isArray(v) && v.kind === 'stream') return v;
  return null;
}

function asArray(store: PdfObjectStore, value: PdfValue | undefined): PdfValue[] | null {
  const v = resolve(store, value);
  return Array.isArray(v) ? v : null;
}

function asNumber(store: PdfObjectStore, value: PdfValue | undefined): number | null {
  const v = resolve(store, value);
  return typeof v === 'number' ? v : null;
}

function asName(store: PdfObjectStore, value: PdfValue | undefined): string | null {
  const v = resolve(store, value);
  return v && typeof v === 'object' && !Array.isArray(v) && v.kind === 'name' ? v.value : null;
}

function decodeStreamBytes(store: PdfObjectStore, stream: PdfStream): Uint8Array {
  const filterVal = resolve(store, stream.dict.entries.get('Filter'));
  const filters: string[] = [];
  if (filterVal && typeof filterVal === 'object' && !Array.isArray(filterVal) && filterVal.kind === 'name') {
    filters.push(filterVal.value);
  } else if (Array.isArray(filterVal)) {
    for (const f of filterVal) {
      const name = asName(store, f);
      if (name) filters.push(name);
    }
  }
  let data: Uint8Array = stream.rawData;
  for (const filter of filters) {
    if (filter === 'FlateDecode' || filter === 'Fl') {
      try {
        data = new Uint8Array(zlib.inflateSync(data));
      } catch {
        // Some PDF writers omit the zlib header or have trailing bytes; try raw inflate fallback.
        data = new Uint8Array(zlib.inflateRawSync(data));
      }
    }
  }
  return data;
}

// ---------------------------------------------------------------------------
// Font decoding (ToUnicode CMap, CID widths, Type1 WinAnsi fallback)
// ---------------------------------------------------------------------------

const WIN_ANSI_HIGH: Record<number, number> = {
  0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x0192, 0x84: 0x201e, 0x85: 0x2026, 0x86: 0x2020,
  0x87: 0x2021, 0x88: 0x02c6, 0x89: 0x2030, 0x8a: 0x0160, 0x8b: 0x2039, 0x8c: 0x0152,
  0x8e: 0x017d, 0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c, 0x94: 0x201d, 0x95: 0x2022,
  0x96: 0x2013, 0x97: 0x2014, 0x98: 0x02dc, 0x99: 0x2122, 0x9a: 0x0161, 0x9b: 0x203a,
  0x9c: 0x0153, 0x9e: 0x017e, 0x9f: 0x0178,
};

function decodeWinAnsiByte(byte: number): string {
  const mapped = WIN_ANSI_HIGH[byte];
  if (mapped !== undefined) return String.fromCodePoint(mapped);
  return String.fromCharCode(byte);
}

function decodeUtf16BeHex(hex: string): string {
  if (hex.length <= 2) {
    return String.fromCharCode(parseInt(hex, 16) || 0);
  }
  const units: number[] = [];
  for (let i = 0; i + 4 <= hex.length; i += 4) {
    units.push(parseInt(hex.slice(i, i + 4), 16));
  }
  return String.fromCharCode(...units);
}

interface ParsedFont {
  bytesPerChar: 1 | 2;
  toUnicode: Map<number, string> | null;
  defaultWidth: number;
  widths: Map<number, number>;
  ascent: number;
  descent: number;
}

function parseToUnicodeCMap(cmapText: string): { map: Map<number, string>; bytesPerChar: 1 | 2 } {
  const map = new Map<number, string>();
  let bytesPerChar: 1 | 2 = 2;

  const csRange = cmapText.match(/begincodespacerange([\s\S]*?)endcodespacerange/);
  if (csRange) {
    const firstHex = csRange[1].match(/<([0-9A-Fa-f]+)>/);
    if (firstHex && firstHex[1].length <= 2) {
      bytesPerChar = 1;
    }
  }

  for (const m of cmapText.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
    for (const pair of m[1].matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g)) {
      if (pair[1].length <= 2) bytesPerChar = 1;
      const code = parseInt(pair[1], 16);
      map.set(code, decodeUtf16BeHex(pair[2]));
    }
  }

  for (const m of cmapText.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)) {
    for (const entry of m[1].matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([^\]]+)\])/g)) {
      if (entry[1].length <= 2) bytesPerChar = 1;
      const startCode = parseInt(entry[1], 16);
      const endCode = parseInt(entry[2], 16);
      if (entry[3] !== undefined) {
        const dstHex = entry[3];
        if (dstHex.length <= 4) {
          let cp = parseInt(dstHex, 16);
          for (let c = startCode; c <= endCode; c += 1) {
            map.set(c, String.fromCharCode(cp++));
          }
        } else {
          // Multi-UTF16 unit prefix + incrementing last unit
          const prefix = dstHex.slice(0, -4);
          let tail = parseInt(dstHex.slice(-4), 16);
          for (let c = startCode; c <= endCode; c += 1) {
            map.set(c, decodeUtf16BeHex(prefix + (tail++).toString(16).padStart(4, '0')));
          }
        }
      } else if (entry[4] !== undefined) {
        const dstList = [...entry[4].matchAll(/<([0-9A-Fa-f]+)>/g)];
        for (let c = startCode, idx = 0; c <= endCode && idx < dstList.length; c += 1, idx += 1) {
          map.set(c, decodeUtf16BeHex(dstList[idx][1]));
        }
      }
    }
  }

  return { map, bytesPerChar };
}

function parseFont(store: PdfObjectStore, fontDict: PdfDict): ParsedFont {
  const subtype = asName(store, fontDict.entries.get('Subtype'));
  let bytesPerChar: 1 | 2 = subtype === 'Type0' ? 2 : 1;
  let toUnicode: Map<number, string> | null = null;
  let defaultWidth = 550;
  const widths = new Map<number, number>();
  let ascent = 800;
  let descent = -200;

  const toUnicodeStream = asStream(store, fontDict.entries.get('ToUnicode'));
  if (toUnicodeStream) {
    const text = Buffer.from(decodeStreamBytes(store, toUnicodeStream)).toString('latin1');
    const parsed = parseToUnicodeCMap(text);
    toUnicode = parsed.map;
    bytesPerChar = parsed.bytesPerChar;
  }

  let descriptorDict = asDict(store, fontDict.entries.get('FontDescriptor'));

  if (subtype === 'Type0') {
    defaultWidth = 1000;
    const descendants = asArray(store, fontDict.entries.get('DescendantFonts'));
    const cidFont = descendants && descendants.length > 0 ? asDict(store, descendants[0]) : null;
    if (cidFont) {
      const dw = asNumber(store, cidFont.entries.get('DW'));
      if (dw !== null) defaultWidth = dw;
      if (!descriptorDict) descriptorDict = asDict(store, cidFont.entries.get('FontDescriptor'));

      const wArr = asArray(store, cidFont.entries.get('W'));
      if (wArr) {
        let i = 0;
        while (i < wArr.length) {
          const first = asNumber(store, wArr[i]);
          if (first === null) {
            i += 1;
            continue;
          }
          const next = resolve(store, wArr[i + 1]);
          if (Array.isArray(next)) {
            for (let k = 0; k < next.length; k += 1) {
              const w = asNumber(store, next[k]);
              if (w !== null) widths.set(first + k, w);
            }
            i += 2;
          } else {
            const last = asNumber(store, next);
            const w = asNumber(store, wArr[i + 2]);
            if (last !== null && w !== null) {
              for (let c = first; c <= last; c += 1) widths.set(c, w);
            }
            i += 3;
          }
        }
      }
    }
  } else {
    const firstChar = asNumber(store, fontDict.entries.get('FirstChar')) ?? 0;
    const wArr = asArray(store, fontDict.entries.get('Widths'));
    if (wArr) {
      for (let k = 0; k < wArr.length; k += 1) {
        const w = asNumber(store, wArr[k]);
        if (w !== null) widths.set(firstChar + k, w);
      }
    }
  }

  if (descriptorDict) {
    const asc = asNumber(store, descriptorDict.entries.get('Ascent'));
    const desc = asNumber(store, descriptorDict.entries.get('Descent'));
    if (asc !== null && asc > 0) ascent = asc;
    if (desc !== null && desc < 0) descent = desc;
  }

  return { bytesPerChar, toUnicode, defaultWidth, widths, ascent, descent };
}

// ---------------------------------------------------------------------------
// Content stream tokenizer & text extractor with matrix math
// ---------------------------------------------------------------------------

type Matrix6 = [number, number, number, number, number, number];

const IDENTITY_MATRIX: Matrix6 = [1, 0, 0, 1, 0, 0];

/** Standard PDF 3x3 affine multiply: applies `a` first, then `b` (i.e. M_a * M_b). */
function multiplyMatrix(a: Matrix6, b: Matrix6): Matrix6 {
  return [
    a[0] * b[0] + a[1] * b[2],
    a[0] * b[1] + a[1] * b[3],
    a[2] * b[0] + a[3] * b[2],
    a[2] * b[1] + a[3] * b[3],
    a[4] * b[0] + a[5] * b[2] + b[4],
    a[4] * b[1] + a[5] * b[3] + b[5],
  ];
}

function transformPoint(m: Matrix6, x: number, y: number): { x: number; y: number } {
  return {
    x: m[0] * x + m[2] * y + m[4],
    y: m[1] * x + m[3] * y + m[5],
  };
}

type StreamOperand =
  | { kind: 'number'; value: number }
  | { kind: 'name'; value: string }
  | { kind: 'bytes'; value: Uint8Array }
  | { kind: 'array'; value: StreamOperand[] };

type StreamToken = StreamOperand | { kind: 'op'; value: string };

function tokenizeContentStream(bytes: Uint8Array): StreamToken[] {
  const tokens: StreamToken[] = [];
  const reader = new ByteReader(bytes);

  const readOperandOrOp = (): StreamToken | undefined => {
    reader.skipWsAndComments();
    if (reader.pos >= reader.end) return undefined;
    const b = reader.buf[reader.pos];

    if (b === 0x28) {
      return { kind: 'bytes', value: reader.readLiteralStringBytes() };
    }
    if (b === 0x3c) {
      if (reader.peekAt(1) === 0x3c) {
        // Inline dict << ... >> inside content stream (e.g. marked content props): skip cleanly
        reader.readValue();
        return readOperandOrOp();
      }
      return { kind: 'bytes', value: reader.readHexStringBytes() };
    }
    if (b === 0x2f) {
      return { kind: 'name', value: reader.readName() };
    }
    if (b === 0x5b) {
      reader.pos += 1;
      const items: StreamOperand[] = [];
      while (reader.pos < reader.end) {
        reader.skipWsAndComments();
        if (reader.peek() === 0x5d) {
          reader.pos += 1;
          break;
        }
        const tok = readOperandOrOp();
        if (!tok) break;
        if (tok.kind !== 'op') items.push(tok);
      }
      return { kind: 'array', value: items };
    }
    if (b === 0x5d || b === 0x3e) {
      reader.pos += 1;
      return readOperandOrOp();
    }

    const word = reader.readWord();
    if (!word) {
      reader.pos += 1;
      return undefined;
    }
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(word)) {
      return { kind: 'number', value: Number(word) };
    }
    return { kind: 'op', value: word };
  };

  while (reader.pos < reader.end) {
    const tok = readOperandOrOp();
    if (tok) tokens.push(tok);
  }
  return tokens;
}

interface ClipRect {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  empty: boolean;
}

function intersectRects(a: ClipRect, b: ClipRect): ClipRect {
  if (a.empty || b.empty) return { x1: 0, y1: 0, x2: 0, y2: 0, empty: true };
  const x1 = Math.max(a.x1, b.x1);
  const y1 = Math.max(a.y1, b.y1);
  const x2 = Math.min(a.x2, b.x2);
  const y2 = Math.min(a.y2, b.y2);
  if (x2 <= x1 || y2 <= y1) return { x1: 0, y1: 0, x2: 0, y2: 0, empty: true };
  return { x1, y1, x2, y2, empty: false };
}

function unionRects(a: ClipRect | null, b: ClipRect): ClipRect {
  if (!a) return b;
  if (a.empty) return b;
  if (b.empty) return a;
  return {
    x1: Math.min(a.x1, b.x1),
    y1: Math.min(a.y1, b.y1),
    x2: Math.max(a.x2, b.x2),
    y2: Math.max(a.y2, b.y2),
    empty: false,
  };
}

function boxIntersectsRect(x1: number, y1: number, x2: number, y2: number, r: ClipRect): boolean {
  if (r.empty) return false;
  // Require strict positive overlap in both axes (degenerate zero-width boxes still check bounds)
  const horizOk = x2 > x1 ? x2 > r.x1 && x1 < r.x2 : x1 >= r.x1 && x1 <= r.x2;
  const vertOk = y2 > y1 ? y2 > r.y1 && y1 < r.y2 : y1 >= r.y1 && y1 <= r.y2;
  return horizOk && vertOk;
}

interface GraphicsState {
  ctm: Matrix6;
  fontName: string | null;
  fontSize: number;
  hScale: number;
  charSpace: number;
  wordSpace: number;
  leading: number;
  rise: number;
  textRenderMode: number;
  clipRect: ClipRect | null;
  unsupportedClip: boolean;
}

function cloneState(s: GraphicsState): GraphicsState {
  return {
    ...s,
    ctm: [...s.ctm] as Matrix6,
    clipRect: s.clipRect ? { ...s.clipRect } : null,
  };
}

function decodeGlyphBytes(
  raw: Uint8Array,
  font: ParsedFont | null,
  fontSize: number,
  hScale: number,
  charSpace: number,
  wordSpace: number,
): { text: string; advanceTextSpace: number } {
  const bytesPerChar = font?.bytesPerChar ?? 1;
  const scale = hScale / 100;
  let text = '';
  let advance = 0;

  if (bytesPerChar === 2) {
    for (let i = 0; i + 1 < raw.length; i += 2) {
      const code = (raw[i] << 8) | raw[i + 1];
      const decoded = font?.toUnicode?.get(code) ?? (code >= 0x20 && code < 0xffff ? String.fromCharCode(code) : '');
      text += decoded;
      const w = font?.widths.get(code) ?? font?.defaultWidth ?? 1000;
      advance += ((w / 1000) * fontSize + charSpace + (decoded === ' ' ? wordSpace : 0)) * scale;
    }
  } else {
    for (let i = 0; i < raw.length; i += 1) {
      const code = raw[i];
      const decoded = font?.toUnicode?.get(code) ?? decodeWinAnsiByte(code);
      text += decoded;
      const w = font?.widths.get(code) ?? font?.defaultWidth ?? 550;
      advance += ((w / 1000) * fontSize + charSpace + (code === 0x20 ? wordSpace : 0)) * scale;
    }
  }

  return { text, advanceTextSpace: advance };
}

function extractPageFromContent(
  pageNumber: number,
  widthPt: number,
  heightPt: number,
  contentBytes: Uint8Array,
  fonts: Map<string, ParsedFont>,
  visiblePageBox: ClipRect,
): ExtractedPdfPage {
  const tokens = tokenizeContentStream(contentBytes);
  const stack: GraphicsState[] = [];
  let state: GraphicsState = {
    ctm: [...IDENTITY_MATRIX] as Matrix6,
    fontName: null,
    fontSize: 12,
    hScale: 100,
    charSpace: 0,
    wordSpace: 0,
    leading: 0,
    rise: 0,
    textRenderMode: 0,
    clipRect: null,
    unsupportedClip: false,
  };

  // Current path construction state for `re W n` clipping
  let pathRect: ClipRect | null = null;
  let pathComplex = false;
  let pendingClip = false;

  let tm: Matrix6 = [...IDENTITY_MATRIX] as Matrix6;
  let tlm: Matrix6 = [...IDENTITY_MATRIX] as Matrix6;
  const operands: StreamOperand[] = [];
  const items: PdfTextBox[] = [];
  let order = 0;

  const numArg = (idx: number, fallback = 0): number => {
    const op = operands[idx];
    return op && op.kind === 'number' ? op.value : fallback;
  };

  const endPath = () => {
    if (pendingClip) {
      if (pathComplex) {
        // Fail closed on non-rectangular clip paths rather than counting potentially hidden text.
        state.unsupportedClip = true;
      } else if (pathRect !== null) {
        state.clipRect = state.clipRect ? intersectRects(state.clipRect, pathRect) : pathRect;
      }
    }
    pathRect = null;
    pathComplex = false;
    pendingClip = false;
  };

  const emitShowSegments = (segments: StreamOperand[]) => {
    const font = state.fontName ? fonts.get(state.fontName) ?? null : null;
    const fontSize = state.fontSize || 12;
    const scale = state.hScale / 100;
    const trm = multiplyMatrix(tm, state.ctm);
    const rotated = Math.abs(trm[1]) > 1e-3 || Math.abs(trm[2]) > 1e-3;

    let combinedText = '';
    let advanceTotal = 0;

    for (const seg of segments) {
      if (seg.kind === 'bytes') {
        const decoded = decodeGlyphBytes(seg.value, font, fontSize, state.hScale, state.charSpace, state.wordSpace);
        combinedText += decoded.text;
        advanceTotal += decoded.advanceTextSpace;
      } else if (seg.kind === 'number') {
        // TJ adjustment: shifts text space left by (adj / 1000) * fontSize * hScale
        advanceTotal += -(seg.value / 1000) * fontSize * scale;
      }
    }

    // Advance Tm by total horizontal displacement
    tm = multiplyMatrix([1, 0, 0, 1, advanceTotal, 0], tm);

    if (combinedText.length === 0) return;

    // R6c-B visible-text-only filters:
    // 1. Text render mode 3 (invisible) is never visible.
    if (state.textRenderMode === 3) return;
    // 2. Fail closed under unsupported non-rectangular clip paths.
    if (state.unsupportedClip) return;

    const ascentText = ((font?.ascent ?? 800) / 1000) * fontSize;
    const descentText = ((font?.descent ?? -200) / 1000) * fontSize;
    const y0 = state.rise;

    const corners = [
      transformPoint(trm, 0, y0 + descentText),
      transformPoint(trm, advanceTotal, y0 + descentText),
      transformPoint(trm, 0, y0 + ascentText),
      transformPoint(trm, advanceTotal, y0 + ascentText),
    ];

    const xs = corners.map((p) => p.x);
    // Flip PDF bottom-left y into top-down page points
    const ysTopDown = corners.map((p) => heightPt - p.y);
    const x1 = Math.min(...xs);
    const x2 = Math.max(...xs);
    const y1 = Math.min(...ysTopDown);
    const y2 = Math.max(...ysTopDown);

    // 3. Text completely outside the page box (MediaBox/CropBox) is not visible.
    if (!boxIntersectsRect(x1, y1, x2, y2, visiblePageBox)) return;
    // 4. Text completely outside the active clipping rectangle (`re W n`) is not visible.
    if (state.clipRect !== null && !boxIntersectsRect(x1, y1, x2, y2, state.clipRect)) return;

    const effScaleY = Math.hypot(trm[2], trm[3]) || 1;
    items.push({
      text: combinedText,
      x1,
      y1,
      x2,
      y2,
      fontSizePt: Math.abs(fontSize * effScaleY),
      rotated,
      order: order++,
    });
  };

  for (const tok of tokens) {
    if (tok.kind !== 'op') {
      operands.push(tok);
      continue;
    }

    switch (tok.value) {
      case 'q':
        stack.push(cloneState(state));
        break;
      case 'Q':
        if (stack.length > 0) state = stack.pop()!;
        break;
      case 'cm':
        if (operands.length >= 6) {
          const m: Matrix6 = [numArg(0), numArg(1), numArg(2), numArg(3), numArg(4), numArg(5)];
          state.ctm = multiplyMatrix(m, state.ctm);
        }
        break;
      case 're':
        if (operands.length >= 4) {
          const rx = numArg(0);
          const ry = numArg(1);
          const rw = numArg(2);
          const rh = numArg(3);
          const pts = [
            transformPoint(state.ctm, rx, ry),
            transformPoint(state.ctm, rx + rw, ry),
            transformPoint(state.ctm, rx, ry + rh),
            transformPoint(state.ctm, rx + rw, ry + rh),
          ];
          const rxs = pts.map((p) => p.x);
          const rys = pts.map((p) => heightPt - p.y);
          const rect: ClipRect = {
            x1: Math.min(...rxs),
            y1: Math.min(...rys),
            x2: Math.max(...rxs),
            y2: Math.max(...rys),
            empty: rw === 0 || rh === 0,
          };
          pathRect = unionRects(pathRect, rect);
        }
        break;
      case 'm':
      case 'l':
      case 'c':
      case 'v':
      case 'y':
        pathComplex = true;
        break;
      case 'W':
      case 'W*':
        pendingClip = true;
        break;
      case 'n':
      case 'S':
      case 's':
      case 'f':
      case 'F':
      case 'f*':
      case 'B':
      case 'B*':
      case 'b':
      case 'b*':
        endPath();
        break;
      case 'BT':
        tm = [...IDENTITY_MATRIX] as Matrix6;
        tlm = [...IDENTITY_MATRIX] as Matrix6;
        break;
      case 'ET':
        break;
      case 'Tr':
        if (operands.length >= 1) state.textRenderMode = Math.trunc(numArg(0, 0));
        break;
      case 'Tf':
        if (operands.length >= 2 && operands[0].kind === 'name') {
          state.fontName = operands[0].value;
          state.fontSize = numArg(1, 12);
        }
        break;
      case 'Tm':
        if (operands.length >= 6) {
          const m: Matrix6 = [numArg(0), numArg(1), numArg(2), numArg(3), numArg(4), numArg(5)];
          tm = [...m] as Matrix6;
          tlm = [...m] as Matrix6;
        }
        break;
      case 'Td':
        if (operands.length >= 2) {
          tlm = multiplyMatrix([1, 0, 0, 1, numArg(0), numArg(1)], tlm);
          tm = [...tlm] as Matrix6;
        }
        break;
      case 'TD':
        if (operands.length >= 2) {
          state.leading = -numArg(1);
          tlm = multiplyMatrix([1, 0, 0, 1, numArg(0), numArg(1)], tlm);
          tm = [...tlm] as Matrix6;
        }
        break;
      case 'T*':
        tlm = multiplyMatrix([1, 0, 0, 1, 0, -state.leading], tlm);
        tm = [...tlm] as Matrix6;
        break;
      case 'TL':
        if (operands.length >= 1) state.leading = numArg(0);
        break;
      case 'Tz':
        if (operands.length >= 1) state.hScale = numArg(0, 100);
        break;
      case 'Tc':
        if (operands.length >= 1) state.charSpace = numArg(0);
        break;
      case 'Tw':
        if (operands.length >= 1) state.wordSpace = numArg(0);
        break;
      case 'Ts':
        if (operands.length >= 1) state.rise = numArg(0);
        break;
      case 'Tj':
        if (operands.length >= 1 && operands[0].kind === 'bytes') {
          emitShowSegments([operands[0]]);
        }
        break;
      case 'TJ':
        if (operands.length >= 1 && operands[0].kind === 'array') {
          emitShowSegments(operands[0].value);
        }
        break;
      case "'":
        tlm = multiplyMatrix([1, 0, 0, 1, 0, -state.leading], tlm);
        tm = [...tlm] as Matrix6;
        if (operands.length >= 1 && operands[0].kind === 'bytes') {
          emitShowSegments([operands[0]]);
        }
        break;
      case '"':
        if (operands.length >= 3 && operands[2].kind === 'bytes') {
          state.wordSpace = numArg(0);
          state.charSpace = numArg(1);
          tlm = multiplyMatrix([1, 0, 0, 1, 0, -state.leading], tlm);
          tm = [...tlm] as Matrix6;
          emitShowSegments([operands[2]]);
        }
        break;
      default:
        break;
    }

    operands.length = 0;
  }

  return {
    pageNumber,
    widthPt,
    heightPt,
    text: items.map((it) => it.text).join(''),
    items,
  };
}

// ---------------------------------------------------------------------------
// Page tree traversal & public API
// ---------------------------------------------------------------------------

interface PageNodeSpec {
  dict: PdfDict;
  mediaBox: [number, number, number, number];
  cropBox: [number, number, number, number] | null;
  resources: PdfDict | null;
}

function parseMediaBox(store: PdfObjectStore, val: PdfValue | undefined): [number, number, number, number] | null {
  const arr = asArray(store, val);
  if (!arr || arr.length < 4) return null;
  const nums = arr.slice(0, 4).map((v) => asNumber(store, v));
  if (nums.some((n) => n === null)) return null;
  return nums as [number, number, number, number];
}

function collectPages(
  store: PdfObjectStore,
  nodeVal: PdfValue | undefined,
  inheritedBox: [number, number, number, number],
  inheritedCropBox: [number, number, number, number] | null,
  inheritedResources: PdfDict | null,
  out: PageNodeSpec[],
  visited = new Set<PdfDict>(),
): void {
  const dict = asDict(store, nodeVal);
  if (!dict || visited.has(dict)) return;
  visited.add(dict);

  const mediaBox = parseMediaBox(store, dict.entries.get('MediaBox')) ?? inheritedBox;
  const cropBox = parseMediaBox(store, dict.entries.get('CropBox')) ?? inheritedCropBox;
  const resources = asDict(store, dict.entries.get('Resources')) ?? inheritedResources;
  const type = asName(store, dict.entries.get('Type'));

  if (type === 'Pages' || dict.entries.has('Kids')) {
    const kids = asArray(store, dict.entries.get('Kids'));
    if (!kids) return;
    for (const kid of kids) {
      collectPages(store, kid, mediaBox, cropBox, resources, out, visited);
    }
    return;
  }

  if (type === 'Page') {
    out.push({ dict, mediaBox, cropBox, resources });
  }
}

export function extractPdfPages(pdfBytes: Uint8Array): ExtractedPdfDocument {
  const store = parsePdfObjects(pdfBytes);

  // Locate Catalog (/Root from trailer, or scan for /Type /Catalog)
  let catalog: PdfDict | null = store.trailer ? asDict(store, store.trailer.entries.get('Root')) : null;
  if (!catalog) {
    for (const obj of store.objects.values()) {
      const d = asDict(store, obj);
      if (d && asName(store, d.entries.get('Type')) === 'Catalog') {
        catalog = d;
        break;
      }
    }
  }

  const pageSpecs: PageNodeSpec[] = [];
  const defaultBox: [number, number, number, number] = [0, 0, 595.28, 841.89];
  if (catalog) {
    collectPages(store, catalog.entries.get('Pages'), defaultBox, null, null, pageSpecs);
  }
  if (pageSpecs.length === 0) {
    // Fallback: collect /Type /Page objects in object number order
    for (const num of [...store.objects.keys()].sort((a, b) => a - b)) {
      const d = asDict(store, store.objects.get(num));
      if (d && asName(store, d.entries.get('Type')) === 'Page') {
        pageSpecs.push({
          dict: d,
          mediaBox: parseMediaBox(store, d.entries.get('MediaBox')) ?? defaultBox,
          cropBox: parseMediaBox(store, d.entries.get('CropBox')),
          resources: asDict(store, d.entries.get('Resources')),
        });
      }
    }
  }

  const fontCache = new Map<PdfDict, ParsedFont>();
  const pages: ExtractedPdfPage[] = [];

  for (let i = 0; i < pageSpecs.length; i += 1) {
    const spec = pageSpecs[i];
    const mMinX = Math.min(spec.mediaBox[0], spec.mediaBox[2]);
    const mMaxX = Math.max(spec.mediaBox[0], spec.mediaBox[2]);
    const mMinY = Math.min(spec.mediaBox[1], spec.mediaBox[3]);
    const mMaxY = Math.max(spec.mediaBox[1], spec.mediaBox[3]);
    const widthPt = mMaxX - mMinX;
    const heightPt = mMaxY - mMinY;

    let visiblePageBox: ClipRect = {
      x1: mMinX,
      y1: heightPt - mMaxY,
      x2: mMaxX,
      y2: heightPt - mMinY,
      empty: widthPt <= 0 || heightPt <= 0,
    };
    if (spec.cropBox) {
      const cMinX = Math.min(spec.cropBox[0], spec.cropBox[2]);
      const cMaxX = Math.max(spec.cropBox[0], spec.cropBox[2]);
      const cMinY = Math.min(spec.cropBox[1], spec.cropBox[3]);
      const cMaxY = Math.max(spec.cropBox[1], spec.cropBox[3]);
      visiblePageBox = intersectRects(visiblePageBox, {
        x1: cMinX,
        y1: heightPt - cMaxY,
        x2: cMaxX,
        y2: heightPt - cMinY,
        empty: cMaxX <= cMinX || cMaxY <= cMinY,
      });
    }

    const fonts = new Map<string, ParsedFont>();
    const fontTable = spec.resources ? asDict(store, spec.resources.entries.get('Font')) : null;
    if (fontTable) {
      for (const [fontKey, fontVal] of fontTable.entries) {
        const fontDict = asDict(store, fontVal);
        if (!fontDict) continue;
        let parsed = fontCache.get(fontDict);
        if (!parsed) {
          parsed = parseFont(store, fontDict);
          fontCache.set(fontDict, parsed);
        }
        fonts.set(fontKey, parsed);
      }
    }

    const contentsVal = resolve(store, spec.dict.entries.get('Contents'));
    const chunks: Uint8Array[] = [];
    if (contentsVal && typeof contentsVal === 'object' && !Array.isArray(contentsVal) && contentsVal.kind === 'stream') {
      chunks.push(decodeStreamBytes(store, contentsVal));
    } else if (Array.isArray(contentsVal)) {
      for (const entry of contentsVal) {
        const stream = asStream(store, entry);
        if (stream) chunks.push(decodeStreamBytes(store, stream));
      }
    }

    const contentBytes =
      chunks.length === 1
        ? chunks[0]
        : chunks.length > 1
          ? new Uint8Array(Buffer.concat(chunks.map((c) => Buffer.concat([Buffer.from(c), Buffer.from('\n')]))))
          : new Uint8Array(0);

    pages.push(extractPageFromContent(i + 1, widthPt, heightPt, contentBytes, fonts, visiblePageBox));
  }

  return {
    pageCount: pages.length,
    pages,
  };
}
