/**
 * Talks to Microsoft Graph as the person who signed in. A tool's code builds a path from fixed
 * text and encoded values, and this module turns that into exactly one request to the configured
 * Graph host, made with that person's own token, and shapes the answer.
 */
import type { Config } from './config.ts';
import { ArgumentError } from './schema.ts';
import type { Profile } from './types.ts';

const REQUEST_TIMEOUT_MS = 25_000;
const MAX_RESPONSE_BYTES = 6 * 1024 * 1024;
export const MAX_DOWNLOAD_BYTES = 10 * 1024 * 1024;

export type FetchLike = (input: string, init?: RequestInit) => Promise<Response>;

/** Microsoft could not be reached. Safe to show to the caller. */
export class UpstreamError extends Error {}

/** Which Microsoft service answered with an error, as the caller is told. */
export type Service = 'Microsoft Graph' | 'SharePoint' | 'Microsoft Entra';

/** Graph (or SharePoint, or Entra on its behalf) answered with an error. `message` is safe to show to the caller. */
export class GraphError extends Error {
  readonly status: number;
  readonly code: string;
  readonly retryAfter?: string;
  readonly service: Service;
  /** For SharePoint: the SharePoint permissions the token the request was made with carried. */
  readonly granted?: string[];
  constructor(status: number, code: string, message: string, retryAfter?: string, service: Service = 'Microsoft Graph', granted?: string[]) {
    super(message);
    this.status = status;
    this.code = code;
    this.retryAfter = retryAfter;
    this.service = service;
    this.granted = granted;
  }
}

// --- building requests ------------------------------------------------------

/**
 * Renders one value as a path segment. This is a security boundary: the value must not be able
 * to change which endpoint is called (think "..", "/" or "?"), because permissions are granted
 * per tool and each tool is bound to its endpoints.
 */
export function segment(value: unknown): string {
  if (typeof value !== 'string' && typeof value !== 'number') throw new ArgumentError('An identifier must be a string.');
  const text = String(value);
  // eslint-disable-next-line no-control-regex
  if (!text || text.length > 1024 || /^\.+$/.test(text) || /[\u0000-\u001f\u007f\\]/.test(text)) {
    throw new ArgumentError(`"${text.slice(0, 40)}" is not a valid identifier.`);
  }
  // Everything that could end the segment is encoded, "/" included: some Graph ids contain one.
  return encodeURIComponent(text);
}

/** A path made of fixed text and encoded values: p`/users/${id}/messages`. */
export function p(strings: TemplateStringsArray, ...values: unknown[]): string {
  return strings.reduce((path, part, index) => path + part + (index < values.length ? segment(values[index]) : ''), '');
}

/** A value inside an OData string literal: '...' with quotes doubled. */
export function quote(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

/** A phrase for $search: wrapped in double quotes, with the ones inside escaped. */
export function searchPhrase(value: string): string {
  return `"${value.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;
}

export type QueryValue = string | number | boolean | undefined;

function encodeQuery(query: Record<string, QueryValue>): string {
  const parts: string[] = [];
  for (const [name, value] of Object.entries(query)) {
    if (value === undefined || value === '') continue;
    // "$" and "@" stay readable; spaces go out as %20, which Graph reads the same everywhere.
    parts.push(`${encodeURIComponent(name).replace(/%24/g, '$').replace(/%40/g, '@')}=${encodeURIComponent(String(value))}`);
  }
  return parts.join('&');
}

/** What a page of results hands back for the next one: the query of Graph's nextLink, never its address. */
function cursorFrom(nextLink: unknown): string | undefined {
  if (typeof nextLink !== 'string') return undefined;
  const mark = nextLink.indexOf('?');
  return mark === -1 ? undefined : nextLink.slice(mark + 1);
}

const CURSOR = /^[A-Za-z0-9%$_.~!*'()=&+,:;@/-]{1,6000}$/;

export interface GraphRequest {
  method?: 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';
  /** Path under the API version, built with p`...`. */
  path: string;
  query?: Record<string, QueryValue>;
  headers?: Record<string, string>;
  /** A JSON value, or bytes for an upload. */
  body?: unknown;
  contentType?: string;
  beta?: boolean;
  /** A cursor from an earlier page. It replaces `query`; the path is always this request's own. */
  cursor?: string;
}

export interface GraphReply {
  status: number;
  headers: Headers;
  /** Parsed JSON, or undefined when the answer had no JSON body. */
  data: any;
  text: string;
}

/** An access token for a service other than Graph, such as one SharePoint host. */
export interface ResourceToken {
  accessToken: string;
  /** When it stops working, in milliseconds since 1970. */
  expiresAt: number;
  /** The permissions it carries, without the resource prefix, e.g. ["AllSites.Manage"]. */
  scopes: string[];
}

/** Who signed in, and with what. Set by the auth layer, never by the request body. */
export interface Session {
  profile: Profile;
  accessToken: string;
  /** Graph permissions Entra granted this sign-in. */
  scopes: string[];
  user: { id: string; upn: string; name: string };
  /**
   * Gets a token for another resource (a SharePoint host, as https://contoso.sharepoint.com) from
   * the same sign-in, asking for `scopes` there. Absent where the sign-in cannot do that.
   */
  resourceToken?: (resource: string, scopes: readonly string[]) => Promise<ResourceToken>;
}

export function describeFailure(error: unknown): string {
  if (error instanceof Error && (error.name === 'TimeoutError' || error.name === 'AbortError')) return 'timed out';
  // The detail goes to the operator's logs; the caller only learns that it failed.
  console.error(JSON.stringify({ event: 'upstream_failure', message: error instanceof Error ? error.message : String(error) }));
  return 'network error';
}

export async function readBytes(response: Response, limit: number): Promise<{ bytes: Uint8Array; truncated: boolean }> {
  if (!response.body) return { bytes: new Uint8Array(), truncated: false };
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  let truncated = false;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    if (size + value.length > limit) {
      chunks.push(value.subarray(0, limit - size));
      size = limit;
      truncated = true;
      await reader.cancel().catch(() => {});
      break;
    }
    chunks.push(value);
    size += value.length;
  }
  const bytes = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.length;
  }
  return { bytes, truncated };
}

export async function readText(response: Response, limit: number): Promise<{ text: string; truncated: boolean }> {
  const { bytes, truncated } = await readBytes(response, limit);
  return { text: new TextDecoder().decode(bytes), truncated };
}

/** Graph's error code and message, trimmed. Graph's messages describe the request, not secrets. */
export function graphError(status: number, text: string, headers: Headers): GraphError {
  let code = '';
  let message = '';
  try {
    const parsed = JSON.parse(text);
    const error = parsed?.error;
    if (typeof error?.code === 'string') code = error.code.slice(0, 80);
    if (typeof error?.message === 'string') message = error.message.slice(0, 600);
  } catch {
    message = text.slice(0, 300);
  }
  return new GraphError(status, code, message, headers.get('Retry-After') ?? undefined);
}

export class Graph {
  readonly session: Session;
  readonly #config: Config;

  constructor(config: Config, session: Session) {
    this.#config = config;
    this.session = session;
  }

  get maxResponseChars(): number {
    return this.#config.maxResponseChars;
  }

  /** What the SharePoint client needs from the settings, and nothing else of them. */
  get sharePointSettings(): { sites: readonly string[]; allowLocal: boolean; fetch?: FetchLike } {
    return { sites: this.#config.sharePointSites, allowLocal: this.#config.allowCustomHosts, fetch: this.#config.fetch };
  }

  /** The address other Graph objects are referred to by in request bodies ("@odata.bind"). */
  reference(path: string): string {
    return `https://graph.microsoft.com/v1.0${path}`;
  }

  #url(request: GraphRequest): string {
    const base = `${this.#config.graphUrl}/${request.beta ? 'beta' : 'v1.0'}`;
    if (!request.path.startsWith('/')) throw new Error('graph path must start with /');
    let search = encodeQuery(request.query ?? {});
    if (request.cursor !== undefined) {
      if (!CURSOR.test(request.cursor)) throw new ArgumentError('"cursor" is not a value this server returned. Pass nextCursor from the previous page unchanged.');
      search = request.cursor;
    }
    const url = `${base}${request.path}${search ? `?${search}` : ''}`;
    // Belt and braces: after URL normalisation the request must still be for the path the tool built.
    const parsed = new URL(url);
    const expected = new URL(base);
    if (parsed.origin !== expected.origin || parsed.pathname !== `${expected.pathname}${request.path}`) {
      throw new ArgumentError('The arguments do not form a valid request.');
    }
    return url;
  }

  /** One request to Graph. Returns whatever Graph answered, error or not; never follows a redirect. */
  async send(request: GraphRequest): Promise<Response> {
    const url = this.#url(request);
    // Held in a local so the platform's fetch is never called as a method of the config.
    const fetcher: FetchLike = this.#config.fetch ?? fetch;
    const headers: Record<string, string> = { Accept: 'application/json', ...request.headers, Authorization: `Bearer ${this.session.accessToken}` };
    let body: BodyInit | undefined;
    if (request.body instanceof Uint8Array) {
      body = request.body;
      headers['Content-Type'] = request.contentType ?? 'application/octet-stream';
    } else if (request.body !== undefined) {
      body = JSON.stringify(request.body);
      headers['Content-Type'] = 'application/json';
    }
    try {
      return await fetcher(url, {
        method: request.method ?? 'GET',
        headers,
        body,
        // Never follow a redirect: the token must only ever go to the Graph host.
        redirect: 'manual',
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
    } catch (error) {
      throw new UpstreamError(`The request to Microsoft Graph failed (${describeFailure(error)}).`);
    }
  }

  /** One request, answered with JSON (or nothing). Throws GraphError for anything but success. */
  async call(request: GraphRequest): Promise<GraphReply> {
    const response = await this.send(request);
    const { text, truncated } = await readText(response, MAX_RESPONSE_BYTES);
    if (response.status >= 300 && response.status < 400) {
      throw new GraphError(response.status, 'redirect', 'Microsoft Graph answered with a redirect, which this server does not follow here.');
    }
    if (!response.ok) throw graphError(response.status, text, response.headers);
    if (truncated) throw new GraphError(502, 'tooLarge', 'The response from Microsoft Graph is too large. Ask for less: a smaller "top", fewer fields or a narrower filter.');
    let data: any;
    if (text.trim()) {
      try {
        data = JSON.parse(text);
      } catch {
        data = undefined;
      }
    }
    return { status: response.status, headers: response.headers, data, text };
  }

  /** The JSON of one successful request, with Graph's bookkeeping fields removed. */
  async json(request: GraphRequest): Promise<any> {
    return clean((await this.call(request)).data);
  }

  /** One page of a collection: { value, nextCursor? }. */
  async list(request: GraphRequest): Promise<{ value: any[]; nextCursor?: string; count?: number }> {
    const { data } = await this.call(request);
    const value = Array.isArray(data?.value) ? (clean(data.value) as any[]) : [];
    const nextCursor = cursorFrom(data?.['@odata.nextLink']);
    const count = typeof data?.['@odata.count'] === 'number' ? data['@odata.count'] : undefined;
    return { value, ...(count !== undefined ? { count } : {}), ...(nextCursor ? { nextCursor } : {}) };
  }

  /**
   * Fetches bytes Graph serves through a pre-authenticated link: file content and report
   * downloads answer 302 to a short-lived address on another host. The token is not sent there.
   */
  async download(request: GraphRequest, limit = MAX_DOWNLOAD_BYTES): Promise<{ bytes: Uint8Array; mimeType: string }> {
    let response = await this.send({ ...request, headers: { Accept: '*/*', ...request.headers } });
    if (response.status >= 300 && response.status < 400) {
      const location = response.headers.get('Location') ?? '';
      await response.body?.cancel().catch(() => {});
      response = await this.fetchLink(location);
    }
    if (!response.ok) throw graphError(response.status, (await readText(response, 64 * 1024)).text, response.headers);
    const { bytes, truncated } = await readBytes(response, limit);
    if (truncated) throw new ArgumentError(`The file is larger than ${Math.floor(limit / 1024 / 1024)} MB, which is more than this server will read.`);
    return { bytes, mimeType: (response.headers.get('content-type') ?? '').split(';')[0]!.trim().toLowerCase() };
  }

  /** GETs an address Graph handed out, with no credentials attached. */
  async fetchLink(link: string): Promise<Response> {
    let target: URL;
    try {
      target = new URL(link);
    } catch {
      throw new GraphError(502, 'badLink', 'Microsoft Graph pointed to an address this server cannot read.');
    }
    const local = this.#config.allowCustomHosts && target.protocol === 'http:' && ['localhost', '127.0.0.1'].includes(target.hostname);
    if (target.protocol !== 'https:' && !local) throw new GraphError(502, 'badLink', 'Microsoft Graph pointed to an address that is not https.');
    const fetcher: FetchLike = this.#config.fetch ?? fetch;
    try {
      return await fetcher(target.href, { redirect: 'follow', signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS) });
    } catch (error) {
      throw new UpstreamError(`Downloading from Microsoft 365 failed (${describeFailure(error)}).`);
    }
  }
}

// --- shaping answers --------------------------------------------------------

const DROPPED_KEYS = new Set(['@odata.context', '@odata.etag', '@odata.id', '@odata.editLink', '@odata.nextLink']);

/** Removes Graph's bookkeeping fields, which cost the assistant context and tell it nothing. */
export function clean(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(clean);
  if (typeof value !== 'object' || value === null) return value;
  const result: Record<string, unknown> = {};
  for (const [key, entry] of Object.entries(value)) {
    if (DROPPED_KEYS.has(key) || key.endsWith('@odata.context') || key.endsWith('@odata.navigationLink') || key.endsWith('@odata.associationLink')) continue;
    result[key] = clean(entry);
  }
  return result;
}

const NARROW_HINT = 'Ask for less: a smaller "top", a narrower filter or date range, or fewer fields.';

/** Fits a result into the character budget, keeping JSON valid where it can. */
export function fitToBudget(value: unknown, maxChars: number): string {
  const compact = JSON.stringify(value) ?? 'null';
  if (compact.length <= maxChars) return compact;

  const list = Array.isArray(value) ? value : Array.isArray((value as any)?.value) ? ((value as any).value as unknown[]) : undefined;
  if (list) {
    const kept: string[] = [];
    let used = 2;
    for (const item of list) {
      const text = JSON.stringify(item);
      if (used + text.length + 1 > maxChars) break;
      kept.push(text);
      used += text.length + 1;
    }
    const rest = Array.isArray(value) ? '' : Object.entries(value as Record<string, unknown>)
      .filter(([key]) => key !== 'value' && key !== 'nextCursor')
      .map(([key, entry]) => `,${JSON.stringify(key)}:${JSON.stringify(entry)}`)
      .join('');
    const body = Array.isArray(value) ? `[${kept.join(',')}]` : `{"value":[${kept.join(',')}]${rest}}`;
    return (
      `${body}\n\n[Truncated: showing the first ${kept.length} of ${list.length} items on this page, ` +
      `because the full response is ${compact.length} characters. ${NARROW_HINT}]`
    );
  }
  return `${compact.slice(0, maxChars)}\n\n[Truncated: the response was cut off and is not complete JSON. ${NARROW_HINT}]`;
}

export function toBase64(bytes: Uint8Array): string {
  let binary = '';
  for (let offset = 0; offset < bytes.length; offset += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
  }
  return btoa(binary);
}

export function fromBase64(value: string, where: string): Uint8Array {
  if (!/^[A-Za-z0-9+/]*={0,2}$/.test(value)) throw new ArgumentError(`${where} must be plain base64 with no spaces, line breaks or data: prefix.`);
  try {
    const binary = atob(value);
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);
    return bytes;
  } catch {
    throw new ArgumentError(`${where} is not valid base64.`);
  }
}

// --- Graph permissions ------------------------------------------------------

/** Broad directory permissions that cover the narrower read permissions below. */
const DIRECTORY_COVERS = new Set([
  'User.Read.All', 'User.ReadBasic.All', 'Group.Read.All', 'GroupMember.Read.All', 'Device.Read.All', 'Application.Read.All',
  'Organization.Read.All', 'Domain.Read.All', 'RoleManagement.Read.Directory', 'LicenseAssignment.Read.All',
]);

/** Other Graph permissions that include what `needed` allows, e.g. Mail.ReadWrite for Mail.Read. */
function coveredBy(needed: string): string[] {
  const candidates: string[] = [];
  const add = (scope: string) => {
    if (scope !== needed && !candidates.includes(scope)) candidates.push(scope);
  };
  const widen = (scope: string) => {
    add(scope.replace(/\.ReadBasic(\.|$)/, '.Read$1'));
    add(scope.replace(/\.ReadBasic(\.|$)/, '.ReadWrite$1'));
    add(scope.replace(/\.Read(\.|$)/, '.ReadWrite$1'));
  };
  widen(needed);
  // A permission for the signed-in user alone is covered by the same one for everyone.
  if (/^[A-Za-z]+\.(Read|ReadWrite|ReadBasic)$/.test(needed)) {
    widen(`${needed}.All`);
    add(`${needed}.All`);
  }
  if (DIRECTORY_COVERS.has(needed)) {
    add('Directory.Read.All');
    add('Directory.ReadWrite.All');
  }
  if (needed === 'RoleManagement.Read.Directory') add('RoleManagement.ReadWrite.Directory');
  // Site permissions nest: managing lists includes writing items, full control includes everything.
  const sites = ['Sites.Read.All', 'Sites.ReadWrite.All', 'Sites.Manage.All', 'Sites.FullControl.All'];
  if (sites.includes(needed)) sites.slice(sites.indexOf(needed) + 1).forEach(add);
  return candidates;
}

/** SharePoint's own delegated permissions, narrowest first: each includes the ones before it. */
const SHAREPOINT_LADDER = ['AllSites.Read', 'AllSites.Write', 'AllSites.Manage', 'AllSites.FullControl'];

/** The SharePoint permissions in `needed` that a token carrying `granted` does not hold. */
export function missingSharePointScopes(granted: readonly string[], needed: readonly string[]): string[] {
  const have = new Set(granted.map((scope) => scope.toLowerCase()));
  return needed.filter((scope) => {
    if (have.has(scope.toLowerCase())) return false;
    const rung = SHAREPOINT_LADDER.indexOf(scope);
    return rung === -1 || !SHAREPOINT_LADDER.slice(rung + 1).some((wider) => have.has(wider.toLowerCase()));
  });
}

/** The permissions in `needed` that a sign-in with `granted` does not appear to hold. Advisory: Graph decides. */
export function missingScopes(granted: readonly string[], needed: readonly string[]): string[] {
  const have = new Set(granted.map((scope) => scope.toLowerCase()));
  return needed.filter((scope) => !have.has(scope.toLowerCase()) && !coveredBy(scope).some((wider) => have.has(wider.toLowerCase())));
}
