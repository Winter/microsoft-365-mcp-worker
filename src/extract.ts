/**
 * Turns a downloaded file into something an assistant can read: text files as they are, Word,
 * Excel and PowerPoint files as their text. Office files are zip archives of XML, read here with
 * the platform's own decompression and no third-party parser.
 */
import { toBase64 } from './graph.ts';
import type { ToolResult } from './types.ts';

const TEXT_EXTENSIONS = new Set([
  'txt', 'md', 'markdown', 'csv', 'tsv', 'json', 'jsonl', 'xml', 'html', 'htm', 'log', 'yaml', 'yml', 'ini', 'toml', 'sql',
  'js', 'ts', 'py', 'ps1', 'sh', 'bat', 'css', 'rtf', 'eml', 'ics', 'vcf', 'tex', 'svg',
]);
const MAX_INLINE_BLOB_BYTES = 1024 * 1024;
const MAX_ENTRY_BYTES = 40 * 1024 * 1024;
const MAX_SHEETS = 20;

function extension(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot === -1 ? '' : name.slice(dot + 1).toLowerCase();
}

// --- zip --------------------------------------------------------------------

interface ZipEntry {
  name: string;
  method: number;
  compressedSize: number;
  size: number;
  offset: number;
}

function readEntries(bytes: Uint8Array): ZipEntry[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // The end-of-central-directory record is at the very end, after an optional comment.
  let end = -1;
  for (let index = bytes.length - 22; index >= Math.max(0, bytes.length - 22 - 0xffff); index--) {
    if (view.getUint32(index, true) === 0x06054b50) {
      end = index;
      break;
    }
  }
  if (end === -1) throw new Error('not a zip file');
  const count = view.getUint16(end + 10, true);
  let cursor = view.getUint32(end + 16, true);
  const entries: ZipEntry[] = [];
  const decoder = new TextDecoder();
  for (let index = 0; index < count && cursor + 46 <= bytes.length; index++) {
    if (view.getUint32(cursor, true) !== 0x02014b50) break;
    const nameLength = view.getUint16(cursor + 28, true);
    const extraLength = view.getUint16(cursor + 30, true);
    const commentLength = view.getUint16(cursor + 32, true);
    entries.push({
      name: decoder.decode(bytes.subarray(cursor + 46, cursor + 46 + nameLength)),
      method: view.getUint16(cursor + 10, true),
      compressedSize: view.getUint32(cursor + 20, true),
      size: view.getUint32(cursor + 24, true),
      offset: view.getUint32(cursor + 42, true),
    });
    cursor += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

async function readEntry(bytes: Uint8Array, entry: ZipEntry): Promise<string> {
  if (entry.size > MAX_ENTRY_BYTES) throw new Error('a part of the file is too large to read');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(entry.offset, true) !== 0x04034b50) throw new Error('damaged zip file');
  const start = entry.offset + 30 + view.getUint16(entry.offset + 26, true) + view.getUint16(entry.offset + 28, true);
  const data = bytes.subarray(start, start + entry.compressedSize);
  if (entry.method === 0) return new TextDecoder().decode(data);
  if (entry.method !== 8) throw new Error('unsupported zip compression');
  const stream = new Blob([data as unknown as ArrayBuffer]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  const reader = stream.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.length;
    // A small file can be made to unpack into gigabytes: stop at a size no real document needs.
    if (size > MAX_ENTRY_BYTES) {
      await reader.cancel().catch(() => {});
      throw new Error('a part of the file is too large to read');
    }
    chunks.push(value);
  }
  const merged = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) {
    merged.set(chunk, offset);
    offset += chunk.length;
  }
  return new TextDecoder().decode(merged);
}

// --- Office XML -------------------------------------------------------------

function unescapeXml(value: string): string {
  return value
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, code: string) => String.fromCodePoint(Number(code)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

/** The text of the <prefix:t> runs in a piece of XML, in order. */
function runs(xml: string, prefix: string): string {
  const pattern = new RegExp(`<${prefix}:t(?:\\s[^>]*)?>([\\s\\S]*?)</${prefix}:t>`, 'g');
  let text = '';
  for (const match of xml.matchAll(pattern)) text += match[1];
  return unescapeXml(text);
}

function wordText(xml: string): string {
  // Table cells are paragraphs too. A marker paragraph after each cell and each row lets the
  // cells of a row be joined with tabs and the rows kept on lines of their own.
  const marker = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const marked = xml
    .replace(/<\/w:tc>/g, marker('\t'))
    .replace(/<\/w:tr>/g, marker('\u0001'))
    .replace(/<w:tab\/>/g, '<w:t>\t</w:t>')
    .replace(/<w:br\/>/g, '<w:t>\n</w:t>');
  return marked
    .split(/<\/w:p>/)
    .map((paragraph) => runs(paragraph, 'w'))
    .join('\n')
    .replace(/\n\t\n/g, '\t')
    .replace(/\t?\u0001/g, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function numbered(name: string, pattern: RegExp): number {
  return Number(name.match(pattern)?.[1] ?? 0);
}

function columnIndex(reference: string): number {
  let index = 0;
  for (const char of reference.replace(/\d+$/, '')) index = index * 26 + (char.charCodeAt(0) - 64);
  return index - 1;
}

function csvCell(value: string): string {
  return /[",\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

function sheetText(xml: string, shared: string[]): string {
  const rows: string[] = [];
  for (const row of xml.matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)) {
    const cells: string[] = [];
    for (const cell of row[1]!.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attributes = cell[1]!;
      const inner = cell[2] ?? '';
      const reference = attributes.match(/\br="([A-Z]+\d+)"/)?.[1];
      const type = attributes.match(/\bt="([^"]+)"/)?.[1];
      let value = unescapeXml(inner.match(/<v>([\s\S]*?)<\/v>/)?.[1] ?? '');
      if (type === 's') value = shared[Number(value)] ?? '';
      else if (type === 'inlineStr') value = runs(inner.replace(/<(\/?)t\b/g, '<$1x:t'), 'x');
      else if (type === 'b') value = value === '1' ? 'TRUE' : 'FALSE';
      const column = reference ? columnIndex(reference) : cells.length;
      while (cells.length < column) cells.push('');
      cells[column] = csvCell(value);
    }
    rows.push(cells.join(','));
  }
  return rows.join('\n');
}

async function officeText(bytes: Uint8Array, kind: 'docx' | 'pptx' | 'xlsx'): Promise<string> {
  const entries = readEntries(bytes);
  const find = (name: string) => entries.find((entry) => entry.name === name);

  if (kind === 'docx') {
    const document = find('word/document.xml');
    if (!document) throw new Error('no document part');
    return wordText(await readEntry(bytes, document));
  }

  if (kind === 'pptx') {
    const slides = entries.filter((entry) => /^ppt\/slides\/slide\d+\.xml$/.test(entry.name)).sort((a, b) => numbered(a.name, /slide(\d+)/) - numbered(b.name, /slide(\d+)/));
    const parts: string[] = [];
    for (const slide of slides) {
      const number = numbered(slide.name, /slide(\d+)/);
      const xml = await readEntry(bytes, slide);
      const text = xml.split(/<\/a:p>/).map((paragraph) => runs(paragraph, 'a')).filter(Boolean).join('\n');
      const notes = find(`ppt/notesSlides/notesSlide${number}.xml`);
      const noteText = notes ? (await readEntry(bytes, notes)).split(/<\/a:p>/).map((paragraph) => runs(paragraph, 'a')).filter((line) => line && !/^\d+$/.test(line)).join('\n') : '';
      parts.push(`--- Slide ${number} ---\n${text}${noteText ? `\n[Notes]\n${noteText}` : ''}`);
    }
    return parts.join('\n\n');
  }

  const sharedEntry = find('xl/sharedStrings.xml');
  const shared = sharedEntry ? (await readEntry(bytes, sharedEntry)).split(/<\/si>/).slice(0, -1).map((item) => runs(item.replace(/<(\/?)t\b/g, '<$1x:t'), 'x')) : [];
  const workbook = find('xl/workbook.xml');
  const names = workbook ? [...(await readEntry(bytes, workbook)).matchAll(/<sheet\b[^>]*\bname="([^"]*)"/g)].map((match) => unescapeXml(match[1]!)) : [];
  const sheets = entries.filter((entry) => /^xl\/worksheets\/sheet\d+\.xml$/.test(entry.name)).sort((a, b) => numbered(a.name, /sheet(\d+)/) - numbered(b.name, /sheet(\d+)/));
  const parts: string[] = [];
  for (const [index, sheet] of sheets.slice(0, MAX_SHEETS).entries()) {
    parts.push(`--- Sheet ${index + 1}${names[index] ? `: ${names[index]}` : ''} ---\n${sheetText(await readEntry(bytes, sheet), shared)}`);
  }
  if (sheets.length > MAX_SHEETS) parts.push(`[${sheets.length - MAX_SHEETS} more sheets were not read.]`);
  return parts.join('\n\n');
}

// --- the answer -------------------------------------------------------------

export interface ReadOptions {
  /** Where in the text to start, in characters. */
  offset?: number;
  maxChars: number;
  /** Hand back the file itself, as bytes, when it is small enough. */
  asFile?: boolean;
}

function window(text: string, name: string, options: ReadOptions, kind: string): ToolResult {
  const offset = Math.min(options.offset ?? 0, text.length);
  const slice = text.slice(offset, offset + options.maxChars);
  const end = offset + slice.length;
  const footer =
    end < text.length
      ? `\n\n[Characters ${offset}-${end} of ${text.length} in "${name}" (${kind}). More follows: call again with offset ${end}.]`
      : offset > 0
        ? `\n\n[Characters ${offset}-${end} of ${text.length} in "${name}" (${kind}). This is the end.]`
        : '';
  return { text: `${slice}${footer}` };
}

function looksBinary(bytes: Uint8Array): boolean {
  const sample = bytes.subarray(0, 4096);
  let odd = 0;
  for (const byte of sample) if (byte < 9) odd++;
  return odd > 0;
}

/** What a tool returns for a file's bytes: its text where it has any, otherwise the file or a note. */
export async function renderFile(bytes: Uint8Array, name: string, mimeType: string, options: ReadOptions): Promise<ToolResult> {
  const kind = extension(name);
  const file = () =>
    bytes.length <= MAX_INLINE_BLOB_BYTES
      ? { text: `"${name}" (${mimeType || 'unknown type'}, ${bytes.length} bytes) is attached as a file.`, blob: { base64: toBase64(bytes), mimeType: mimeType || 'application/octet-stream', name } }
      : { text: `"${name}" is ${bytes.length} bytes, which is more than the ${MAX_INLINE_BLOB_BYTES / 1024 / 1024} MB this server hands back as a file.` };

  if (options.asFile) return file();

  if (kind === 'docx' || kind === 'pptx' || kind === 'xlsx') {
    try {
      const text = await officeText(bytes, kind);
      return window(text || '[The file has no text.]', name, options, `text extracted from a .${kind} file`);
    } catch (error) {
      return { text: `"${name}" could not be read as a .${kind} file (${error instanceof Error ? error.message : 'unknown problem'}). It may be protected or damaged.` };
    }
  }
  const textual = TEXT_EXTENSIONS.has(kind) || mimeType.startsWith('text/') || /json|xml|csv|yaml/.test(mimeType);
  if (textual || (!kind && !looksBinary(bytes))) {
    return window(new TextDecoder().decode(bytes), name, options, 'text');
  }
  if (kind === 'pdf' || mimeType === 'application/pdf') {
    const attached = file();
    return { ...attached, text: `This server does not extract text from PDF files. ${attached.text}` };
  }
  return file();
}
