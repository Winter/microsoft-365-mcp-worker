import { deflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { renderFile } from '../src/extract.ts';

/** A minimal zip writer: enough to build Office files for the reader under test. */
function zip(files: Record<string, string>, options: { store?: boolean } = {}): Uint8Array {
  const local: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const raw = Buffer.from(content, 'utf8');
    const data = options.store ? raw : deflateRawSync(raw);
    const nameBytes = Buffer.from(name, 'utf8');
    const header = Buffer.alloc(30);
    header.writeUInt32LE(0x04034b50, 0);
    header.writeUInt16LE(20, 4);
    header.writeUInt16LE(options.store ? 0 : 8, 8);
    header.writeUInt32LE(data.length, 18);
    header.writeUInt32LE(raw.length, 22);
    header.writeUInt16LE(nameBytes.length, 26);
    local.push(header, nameBytes, data);
    const entry = Buffer.alloc(46);
    entry.writeUInt32LE(0x02014b50, 0);
    entry.writeUInt16LE(20, 4);
    entry.writeUInt16LE(20, 6);
    entry.writeUInt16LE(options.store ? 0 : 8, 10);
    entry.writeUInt32LE(data.length, 20);
    entry.writeUInt32LE(raw.length, 24);
    entry.writeUInt16LE(nameBytes.length, 28);
    entry.writeUInt32LE(offset, 42);
    central.push(entry, nameBytes);
    offset += header.length + nameBytes.length + data.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(Object.keys(files).length, 8);
  end.writeUInt16LE(Object.keys(files).length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...local, directory, end]));
}

const DOCX = {
  'word/document.xml':
    '<w:document><w:body><w:p><w:r><w:t>Hello </w:t></w:r><w:r><w:t xml:space="preserve">world &amp; all</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>Second</w:t><w:tab/><w:t>line</w:t></w:r></w:p>' +
    '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc></w:tr>' +
    '<w:tr><w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>',
};

const textOf = (result: any): string => result.text;

describe('renderFile', () => {
  it('reads the text of a Word document, tables row by row', async () => {
    const text = textOf(await renderFile(zip(DOCX), 'report.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', { maxChars: 10_000 }));
    expect(text).toContain('Hello world & all');
    expect(text).toContain('Second\tline');
    expect(text).toMatch(/A1\tB1\s*\n\s*A2\tB2/);
  });

  it('reads a stored (uncompressed) zip too', async () => {
    expect(textOf(await renderFile(zip(DOCX, { store: true }), 'report.docx', '', { maxChars: 10_000 }))).toContain('Hello world & all');
  });

  it('reads a spreadsheet as CSV per sheet, resolving shared strings', async () => {
    const xlsx = zip({
      'xl/workbook.xml': '<workbook><sheets><sheet name="Totals &amp; more" sheetId="1"/></sheets></workbook>',
      'xl/sharedStrings.xml': '<sst><si><t>Region</t></si><si><t>North, East</t></si></sst>',
      'xl/worksheets/sheet1.xml':
        '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><t>Amount</t></is></c></row>' +
        '<row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="b"><v>1</v></c><c r="C2"><v>12.5</v></c></row></sheetData></worksheet>',
    });
    const text = textOf(await renderFile(xlsx, 'book.xlsx', '', { maxChars: 10_000 }));
    expect(text).toContain('--- Sheet 1: Totals & more ---');
    expect(text).toContain('Region,,Amount');
    expect(text).toContain('"North, East",TRUE,12.5');
  });

  it('reads slides in order, with their notes', async () => {
    const slide = (words: string) => `<p:sld><a:p><a:r><a:t>${words}</a:t></a:r></a:p></p:sld>`;
    const pptx = zip({
      'ppt/slides/slide10.xml': slide('Tenth'),
      'ppt/slides/slide2.xml': slide('Second'),
      'ppt/slides/slide1.xml': slide('First'),
      'ppt/notesSlides/notesSlide2.xml': '<p:notes><a:p><a:r><a:t>Remember this</a:t></a:r></a:p><a:p><a:r><a:t>2</a:t></a:r></a:p></p:notes>',
    });
    const text = textOf(await renderFile(pptx, 'deck.pptx', '', { maxChars: 10_000 }));
    expect(text.indexOf('First')).toBeLessThan(text.indexOf('Second'));
    expect(text.indexOf('Second')).toBeLessThan(text.indexOf('Tenth'));
    expect(text).toContain('--- Slide 2 ---\nSecond\n[Notes]\nRemember this');
  });

  it('pages long text and says where to continue', async () => {
    const bytes = new TextEncoder().encode('0123456789'.repeat(10));
    const first = textOf(await renderFile(bytes, 'long.txt', 'text/plain', { maxChars: 40 }));
    expect(first.startsWith('0123456789'.repeat(4))).toBe(true);
    expect(first).toContain('call again with offset 40');
    const last = textOf(await renderFile(bytes, 'long.txt', 'text/plain', { maxChars: 40, offset: 80 }));
    expect(last).toContain('This is the end.');
    const whole = textOf(await renderFile(bytes, 'long.txt', 'text/plain', { maxChars: 1000 }));
    expect(whole).toBe('0123456789'.repeat(10));
  });

  it('hands a binary file back as a file, and says so for PDFs', async () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0, 0, 0, 1]);
    const image: any = await renderFile(png, 'logo.png', 'image/png', { maxChars: 1000 });
    expect(image.blob).toMatchObject({ mimeType: 'image/png', name: 'logo.png' });
    const pdf: any = await renderFile(new TextEncoder().encode('%PDF-1.7'), 'a.pdf', 'application/pdf', { maxChars: 1000 });
    expect(pdf.text).toContain('does not extract text from PDF');
    expect(pdf.blob?.mimeType).toBe('application/pdf');
  });

  it('returns the file itself when asked, within the size limit', async () => {
    const small: any = await renderFile(new TextEncoder().encode('a,b'), 'a.csv', 'text/csv', { maxChars: 1000, asFile: true });
    expect(atob(small.blob.base64)).toBe('a,b');
    const large: any = await renderFile(new Uint8Array(1_100_000), 'big.bin', 'application/octet-stream', { maxChars: 1000, asFile: true });
    expect(large.blob).toBeUndefined();
    expect(large.text).toContain('more than');
  });

  it('says so when an Office file cannot be read, without throwing', async () => {
    const broken = textOf(await renderFile(new TextEncoder().encode('not a zip at all'), 'x.docx', '', { maxChars: 1000 }));
    expect(broken).toContain('could not be read as a .docx file');
    const empty = textOf(await renderFile(zip({ 'other.xml': '<x/>' }), 'x.docx', '', { maxChars: 1000 }));
    expect(empty).toContain('could not be read');
  });

  it('refuses a part that would unpack too large', async () => {
    const bomb = zip({ 'word/document.xml': '<w:p><w:r><w:t>' + 'A'.repeat(41 * 1024 * 1024) + '</w:t></w:r></w:p>' });
    expect(bomb.length).toBeLessThan(200_000);
    expect(textOf(await renderFile(bomb, 'bomb.docx', '', { maxChars: 1000 }))).toContain('could not be read');
  });
});
