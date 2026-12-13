/** Shared fixtures: a Config whose "Microsoft" is a function, and grants to call tools with. */
import { TOOLS } from '../src/catalog/index.ts';
import type { Config } from '../src/config.ts';
import type { Grant } from '../src/mcp.ts';
import { resolvePermissions } from '../src/permissions.ts';
import type { Profile } from '../src/types.ts';

export interface Call {
  method: string;
  url: string;
  /** Path after the API version, e.g. /me/messages. */
  path: string;
  version: string;
  query: URLSearchParams;
  headers: Headers;
  /** Parsed JSON body, or the raw body when it is not JSON. */
  body: any;
}

/** The one SharePoint site the test server allows. */
export const SITE = 'https://contoso.sharepoint.com/sites/IT';

export const EVERYTHING = { version: 1, user: { categories: { '*': 'all' } }, admin: { categories: { '*': 'all' } } };

/**
 * A Graph that answers with whatever `route` returns: a Response as is, anything else as JSON
 * with 200, and undefined as an empty 204.
 */
export function fakeMicrosoft(route: (call: Call) => unknown = () => ({})) {
  const calls: Call[] = [];
  const fetcher = async (input: string, init: RequestInit = {}): Promise<Response> => {
    const url = new URL(input);
    const match = url.pathname.match(/^\/(v1\.0|beta)(\/.*)$/);
    let body: any = init.body;
    if (typeof body === 'string') {
      try {
        body = JSON.parse(body);
      } catch {
        // left as text
      }
    }
    const call: Call = { method: init.method ?? 'GET', url: input, path: match?.[2] ?? url.pathname, version: match?.[1] ?? '', query: url.searchParams, headers: new Headers(init.headers), body };
    calls.push(call);
    const answer = await route(call);
    if (answer instanceof Response) return answer;
    if (answer === undefined) return new Response(null, { status: 204 });
    return Response.json(answer);
  };
  return { calls, fetch: fetcher };
}

export function graphFailure(status: number, code: string, message = 'refused'): Response {
  return Response.json({ error: { code, message } }, { status });
}

export function testConfig(overrides: Partial<Config> & { manifest?: unknown; readOnly?: boolean } = {}): Config {
  const { manifest, readOnly, ...rest } = overrides;
  return {
    tenant: '11111111-2222-4333-8444-555555555555',
    loginUrl: 'https://login.microsoftonline.com',
    graphUrl: 'https://graph.microsoft.com',
    apps: {
      user: { clientId: 'aaaaaaaa-1111-4000-8000-000000000001', clientSecret: 'user-secret' },
      admin: { clientId: 'aaaaaaaa-1111-4000-8000-000000000002', clientSecret: 'admin-secret' },
    },
    consentMode: 'preapproved',
    adminRequiresRole: true,
    allowCustomHosts: false,
    maxResponseChars: 60_000,
    toolMode: 'compact',
    permissions: resolvePermissions(manifest ?? EVERYTHING, TOOLS, { readOnly }),
    sharePointSites: [SITE],
    ...rest,
  };
}

export const ME = { id: '00000000-aaaa-4000-8000-00000000a11c', upn: 'alice@contoso.example', name: 'Alice Example' };

/** A grant with every feature of the endpoint, unless told otherwise. */
export function grantFor(config: Config, profile: Profile, features?: string[], scopes: string[] = []): Grant {
  return {
    profile,
    features: features ?? [...config.permissions.features[profile]],
    client: 'test client',
    session: { profile, accessToken: `token-${profile}`, scopes, user: ME },
  };
}

export function textOf(result: { content: unknown }): string {
  return (result.content as { type: string; text?: string }[]).map((part) => part.text ?? '').join('\n');
}
