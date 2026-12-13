/**
 * Talks to SharePoint's own REST API (/_api) as the person who signed in, for what Microsoft Graph
 * does not offer, such as a site's navigation. Like the Graph client, a tool builds a path from
 * fixed text and checked values, and this module turns it into exactly one request, here to one
 * site on the operator's allow-list (SHAREPOINT_SITES) and nowhere else.
 */
import { describeFailure, GraphError, readText, UpstreamError, type FetchLike, type Graph, type ResourceToken } from './graph.ts';
import { ArgumentError } from './schema.ts';

const REQUEST_TIMEOUT_MS = 25_000;
const MAX_RESPONSE_BYTES = 4 * 1024 * 1024;

/** One site on the allow-list. */
export interface Site {
  /** e.g. https://contoso.sharepoint.com/sites/IT */
  url: string;
  /** e.g. https://contoso.sharepoint.com: the resource SharePoint tokens are issued for. */
  origin: string;
  host: string;
  /** Server-relative path, e.g. /sites/IT; empty for the root site. */
  path: string;
}

/**
 * The allow-listed site `value` names. This is the control that keeps the "sites" tools on the
 * sites the operator chose: anything else is refused before any request is made.
 */
export function allowedSite(graph: Graph, value: unknown): Site {
  const { sites, allowLocal } = graph.sharePointSettings;
  if (!sites.length) {
    throw new ArgumentError('No SharePoint site is open to these tools on this server. Whoever runs it chooses them in the SHAREPOINT_SITES setting.');
  }
  const wanted = typeof value === 'string' ? canonicalSite(value, allowLocal) : undefined;
  const match = wanted && sites.find((site) => site.toLowerCase() === wanted.toLowerCase());
  if (!match) {
    throw new ArgumentError(
      `${typeof value === 'string' ? `"${value.slice(0, 200)}"` : 'That'} is not a site these tools may use. Allowed: ${sites.join(', ')}. ` +
        'Give the site address exactly, without a page or library after it.',
    );
  }
  const url = new URL(match);
  return { url: match, origin: url.origin, host: url.host, path: url.pathname.replace(/\/$/, '') };
}

/** A site address as the allow-list keeps it: https, the host in lower case, no trailing slash, no query. */
export function canonicalSite(value: string, allowLocal = false): string | undefined {
  let url: URL;
  try {
    url = new URL(value.trim());
  } catch {
    return undefined;
  }
  const local = allowLocal && url.protocol === 'http:' && ['localhost', '127.0.0.1'].includes(url.hostname);
  if (!local && (url.protocol !== 'https:' || !/^[a-z0-9-]+\.sharepoint\.(com|us|de|cn)$/i.test(url.hostname) || url.port)) return undefined;
  if (url.username || url.password || url.search || url.hash) return undefined;
  const path = url.pathname.replace(/\/+$/, '');
  // Plain path segments only: nothing that could turn into another address once "/_api/..." is added.
  if (path && !/^(\/[A-Za-z0-9._~-]+)+$/.test(path)) return undefined;
  if (path.split('/').some((part) => part === '.' || part === '..' || part.toLowerCase() === '_api' || part.toLowerCase() === '_layouts')) return undefined;
  return `${url.origin.toLowerCase()}${path}`;
}

export interface SharePointRequest {
  method?: 'GET' | 'POST' | 'DELETE';
  /** Path under the site's /_api, such as /web/navigation/QuickLaunch. Built only from fixed text and checked numbers. */
  path: string;
  query?: Record<string, string>;
  /** Sent as JSON in SharePoint's verbose format. */
  body?: unknown;
  /** Sends a POST that SharePoint treats as this method. */
  as?: 'MERGE';
}

/** SharePoint's error message, in either of the shapes it answers with. */
function sharePointError(status: number, text: string, headers: Headers, granted: string[]): GraphError {
  let code = '';
  let message = '';
  try {
    const parsed = JSON.parse(text);
    const error = parsed?.error ?? parsed?.['odata.error'];
    if (typeof error?.code === 'string') code = error.code.slice(0, 120);
    const said = typeof error?.message === 'string' ? error.message : error?.message?.value;
    if (typeof said === 'string') message = said.slice(0, 600);
  } catch {
    message = text.slice(0, 300);
  }
  return new GraphError(status, code, message, headers.get('Retry-After') ?? undefined, 'SharePoint', granted);
}

/** SharePoint's verbose JSON without its envelope: { d: ... } and { results: [...] } unwrapped. */
export function unwrap(value: any): any {
  const inner = value && typeof value === 'object' && 'd' in value ? value.d : value;
  if (inner && typeof inner === 'object' && Array.isArray(inner.results)) return inner.results;
  if (inner && typeof inner === 'object' && Array.isArray(inner.value)) return inner.value;
  return inner;
}

export class SharePoint {
  readonly site: Site;
  readonly #graph: Graph;
  readonly #scopes: readonly string[];
  #token?: ResourceToken;
  /** Shared by requests made at the same time, so they wait for one token instead of each asking Entra. */
  #pending?: Promise<ResourceToken>;

  /** `scopes` are the SharePoint permissions the tool needs, asked for when the server is not in preapproved mode. */
  constructor(graph: Graph, site: Site, scopes: readonly string[]) {
    this.#graph = graph;
    this.site = site;
    this.#scopes = scopes;
  }

  /** The SharePoint permissions the token in use carries, once a request has been made. */
  get granted(): string[] {
    return this.#token?.scopes ?? [];
  }

  async #accessToken(): Promise<ResourceToken> {
    if (this.#token) return this.#token;
    const source = this.#graph.session.resourceToken;
    if (!source) throw new GraphError(401, 'no_sharepoint_token', 'This sign-in cannot be used for SharePoint. Reconnect to this server and sign in again.', undefined, 'SharePoint');
    this.#pending ??= source(this.site.origin, this.#scopes).finally(() => (this.#pending = undefined));
    this.#token = await this.#pending;
    return this.#token;
  }

  #url(request: SharePointRequest): string {
    if (!request.path.startsWith('/')) throw new Error('sharepoint path must start with /');
    const base = `${this.site.url}/_api`;
    // "$" and "@" stay readable, as OData expects them in parameter names; spaces go out as %20.
    const search = Object.entries(request.query ?? {})
      .map(([name, value]) => `${encodeURIComponent(name).replace(/%24/g, '$').replace(/%40/g, '@')}=${encodeURIComponent(value)}`)
      .join('&');
    const url = `${base}${request.path}${search ? `?${search}` : ''}`;
    // As for Graph: after normalisation the request must still be for this site and the path the tool built.
    const parsed = new URL(url);
    if (parsed.origin !== this.site.origin || parsed.pathname !== `${this.site.path}/_api${request.path}`) {
      throw new ArgumentError('The arguments do not form a valid request.');
    }
    return url;
  }

  /** One request. Returns the unwrapped JSON answer, or undefined when there was none. */
  async call(request: SharePointRequest): Promise<any> {
    const url = this.#url(request);
    const token = await this.#accessToken();
    const headers: Record<string, string> = { Accept: 'application/json;odata=verbose', Authorization: `Bearer ${token.accessToken}` };
    if (request.body !== undefined) headers['Content-Type'] = 'application/json;odata=verbose';
    if (request.as) {
      headers['X-HTTP-Method'] = request.as;
      headers['IF-MATCH'] = '*';
    }
    if (request.method === 'DELETE') headers['IF-MATCH'] = '*';
    const fetcher: FetchLike = this.#graph.sharePointSettings.fetch ?? fetch;
    let response: Response;
    try {
      response = await fetcher(url, {
        method: request.as ? 'POST' : (request.method ?? 'GET'),
        headers,
        body: request.body === undefined ? undefined : JSON.stringify(request.body),
        // Never follow a redirect: the token must only ever go to this site's host.
        redirect: 'manual',
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
    } catch (error) {
      throw new UpstreamError(`The request to SharePoint failed (${describeFailure(error)}).`);
    }
    const { text, truncated } = await readText(response, MAX_RESPONSE_BYTES);
    if (response.status >= 300 && response.status < 400) {
      throw new GraphError(response.status, 'redirect', 'SharePoint answered with a redirect, which this server does not follow.', undefined, 'SharePoint', token.scopes);
    }
    if (!response.ok) throw sharePointError(response.status, text, response.headers, token.scopes);
    if (truncated) throw new GraphError(502, 'tooLarge', 'The answer from SharePoint is too large for this server.', undefined, 'SharePoint', token.scopes);
    if (!text.trim()) return undefined;
    try {
      return unwrap(JSON.parse(text));
    } catch {
      throw new GraphError(502, 'notJson', 'SharePoint answered with something that is not JSON.', undefined, 'SharePoint', token.scopes);
    }
  }
}
