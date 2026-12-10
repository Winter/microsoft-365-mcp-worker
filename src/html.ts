/**
 * HTML going out as the signed-in person (mail, Teams messages, event bodies), and HTML coming
 * back from Graph on its way to the assistant.
 */
import { ArgumentError } from './schema.ts';

const ALLOWED_TAGS = new Set([
  'a', 'b', 'i', 'u', 'strong', 'em', 's', 'strike', 'del', 'code', 'pre', 'p', 'br', 'hr', 'div',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'blockquote',
  'table', 'thead', 'tbody', 'tr', 'th', 'td',
]);

const TAG = /<\s*(\/?)\s*([A-Za-z][A-Za-z0-9:-]*)((?:[^>"']|"[^"]*"|'[^']*')*)>/g;
const ATTRIBUTE = /([A-Za-z_:][A-Za-z0-9_.:-]*)\s*(?:=\s*("[^"]*"|'[^']*'|[^\s"'>]+))?/g;

/**
 * Refuses HTML that could do more than format text. An assistant can be talked into writing a
 * message by text it read, and a remote image or a styled link in that message would then carry
 * data out, or mislead whoever opens it. Refused rather than rewritten, so nothing is sent that
 * the assistant did not write.
 */
export function checkOutboundHtml(html: string, where: string): void {
  if (/<!|<\?/.test(html)) throw new ArgumentError(`${where}: comments and <!...> or <?...?> markup are not allowed in HTML.`);
  const leftover = html.replace(TAG, (whole, _closing: string, name: string, rest: string) => {
    const tag = name.toLowerCase();
    if (!ALLOWED_TAGS.has(tag)) {
      throw new ArgumentError(
        `${where}: <${tag}> is not allowed. Use only: ${[...ALLOWED_TAGS].join(', ')}. Images, styles, scripts and embedded content are refused.`,
      );
    }
    const attributes = rest.replace(/\/\s*$/, '');
    for (const match of attributes.matchAll(ATTRIBUTE)) {
      const attribute = match[1]!.toLowerCase();
      const value = (match[2] ?? '').replace(/^["']|["']$/g, '').trim();
      if (tag === 'a' && attribute === 'href') {
        if (!/^(https:|http:|mailto:)/i.test(value)) throw new ArgumentError(`${where}: links must start with https:, http: or mailto:.`);
        continue;
      }
      if ((tag === 'td' || tag === 'th') && (attribute === 'colspan' || attribute === 'rowspan') && /^\d{1,3}$/.test(value)) continue;
      throw new ArgumentError(`${where}: the attribute "${attribute}" on <${tag}> is not allowed. Only href on links is.`);
    }
    return whole.replace(/[<>]/g, '');
  });
  if (/<\s*[A-Za-z/]/.test(leftover)) throw new ArgumentError(`${where}: the HTML has a tag that is not closed properly.`);
}

export interface BodyInput {
  body?: string;
  bodyType?: 'text' | 'html';
}

/** A Graph itemBody from a tool's body/bodyType arguments, with HTML checked. */
export function itemBody(input: BodyInput, where = '"body"'): { contentType: 'text' | 'html'; content: string } | undefined {
  if (input.body === undefined) return undefined;
  const contentType = input.bodyType ?? 'text';
  if (contentType === 'html') checkOutboundHtml(input.body, where);
  return { contentType, content: input.body };
}

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };

/** HTML reduced to readable text, for answers: an assistant needs the words, not the markup. */
export function htmlToText(html: string): string {
  return html
    .replace(/<(script|style|head)\b[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<\s*br\s*\/?\s*>/gi, '\n')
    .replace(/<\s*\/\s*(p|div|tr|li|h[1-6]|table|blockquote)\s*>/gi, '\n')
    .replace(/<\s*li\b[^>]*>/gi, '- ')
    .replace(/<\s*\/\s*t[dh]\s*>/gi, '\t')
    .replace(/<[^>]+>/g, '')
    .replace(/&(#x?[0-9a-f]+|[a-z]+);/gi, (whole, entity: string) => {
      if (entity[0] === '#') {
        const code = entity[1]?.toLowerCase() === 'x' ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10);
        return Number.isFinite(code) && code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
      }
      return ENTITIES[entity.toLowerCase()] ?? whole;
    })
    .replace(/[ \t ]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}
