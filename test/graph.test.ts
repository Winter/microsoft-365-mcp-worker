import { describe, expect, it } from 'vitest';
import { clean, fitToBudget, fromBase64, Graph, GraphError, missingScopes, p, quote, searchPhrase, segment, toBase64, UpstreamError } from '../src/graph.ts';
import { ArgumentError } from '../src/schema.ts';
import { fakeMicrosoft, graphFailure, ME, testConfig } from './helpers.ts';

const session = { profile: 'user' as const, accessToken: 'secret-token', scopes: [], user: ME };

describe('building paths', () => {
  it('encodes every value so it stays one segment', () => {
    expect(p`/users/${'a b@c.example'}/messages/${'AAMk/x+y=='}`).toBe('/users/a%20b%40c.example/messages/AAMk%2Fx%2By%3D%3D');
    expect(segment('../../admin')).toBe('..%2F..%2Fadmin');
    expect(segment('a?b#c')).toBe('a%3Fb%23c');
    expect(segment(42)).toBe('42');
  });

  it.each(['', '.', '..', '...', 'a\\b', 'a\nb', 'a\u0000b'])('refuses %j as an identifier', (value) => {
    expect(() => segment(value)).toThrow(ArgumentError);
  });

  it('refuses things that are not identifiers', () => {
    expect(() => segment({})).toThrow(ArgumentError);
    expect(() => segment(undefined)).toThrow(ArgumentError);
    expect(() => segment('x'.repeat(1025))).toThrow(ArgumentError);
  });

  it('escapes OData and search literals', () => {
    expect(quote("O'Brien")).toBe("'O''Brien'");
    expect(searchPhrase('say "hi" \\ bye')).toBe('"say \\"hi\\" \\\\ bye"');
  });
});

describe('Graph requests', () => {
  it('sends the token to Graph, with the query encoded', async () => {
    const microsoft = fakeMicrosoft(() => ({ id: '1', '@odata.context': 'x' }));
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    const result = await graph.json({ path: '/me', query: { $select: 'id,displayName', $filter: "name eq 'a b'", empty: undefined } });
    expect(result).toEqual({ id: '1' });
    expect(microsoft.calls[0]!.url).toBe("https://graph.microsoft.com/v1.0/me?$select=id%2CdisplayName&$filter=name%20eq%20'a%20b'");
    expect(microsoft.calls[0]!.headers.get('authorization')).toBe('Bearer secret-token');
  });

  it('uses the beta API only when asked', async () => {
    const microsoft = fakeMicrosoft();
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    await graph.json({ path: '/x', beta: true });
    expect(microsoft.calls[0]!.version).toBe('beta');
  });

  it('never lets a caller header replace the token', async () => {
    const microsoft = fakeMicrosoft();
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    await graph.json({ path: '/me', headers: { Authorization: 'Bearer other' } });
    expect(microsoft.calls[0]!.headers.get('authorization')).toBe('Bearer secret-token');
  });

  it('refuses a path that normalises to somewhere else', async () => {
    const microsoft = fakeMicrosoft();
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    await expect(graph.json({ path: '/me/../users' })).rejects.toThrow(ArgumentError);
    await expect(graph.json({ path: '/me?x=1' })).rejects.toThrow(ArgumentError);
    await expect(graph.json({ path: '/me#x' })).rejects.toThrow(ArgumentError);
    expect(microsoft.calls).toEqual([]);
  });

  it('turns a Graph error into a GraphError with its code', async () => {
    const microsoft = fakeMicrosoft(() => Response.json({ error: { code: 'ErrorItemNotFound', message: 'Gone.' } }, { status: 404, headers: { 'Retry-After': '7' } }));
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    const error = await graph.json({ path: '/me/messages/x' }).catch((caught) => caught);
    expect(error).toBeInstanceOf(GraphError);
    expect(error).toMatchObject({ status: 404, code: 'ErrorItemNotFound', message: 'Gone.', retryAfter: '7' });
  });

  it('does not follow a redirect with the token', async () => {
    const microsoft = fakeMicrosoft(() => new Response(null, { status: 302, headers: { Location: 'https://evil.example/' } }));
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    await expect(graph.json({ path: '/me' })).rejects.toMatchObject({ code: 'redirect' });
    expect(microsoft.calls).toHaveLength(1);
  });

  it('reports a network failure without its detail', async () => {
    const graph = new Graph(testConfig({ fetch: async () => { throw new Error('connect ECONNREFUSED 10.0.0.1'); } }), session);
    const error = await graph.json({ path: '/me' }).catch((caught) => caught);
    expect(error).toBeInstanceOf(UpstreamError);
    expect(error.message).not.toContain('10.0.0.1');
  });
});

describe('paging', () => {
  it('hands back the query of the next link, and takes it back on the same path only', async () => {
    const microsoft = fakeMicrosoft((call) =>
      call.query.has('$skiptoken') ? { value: [{ id: 2 }] } : { value: [{ id: 1, '@odata.etag': 'x' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/users?$top=1&$skiptoken=abc%3D', '@odata.count': 9 },
    );
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    const first = await graph.list({ path: '/users', query: { $top: 1 } });
    expect(first).toEqual({ value: [{ id: 1 }], count: 9, nextCursor: '$top=1&$skiptoken=abc%3D' });
    const second = await graph.list({ path: '/users', query: { $top: 1 }, cursor: first.nextCursor });
    expect(second).toEqual({ value: [{ id: 2 }] });
    expect(microsoft.calls[1]!.url).toBe('https://graph.microsoft.com/v1.0/users?$top=1&$skiptoken=abc%3D');
  });

  it.each(['a b', 'x#y', 'a?b', 'x\ny', '', 'a"b', '<x>'])('refuses the cursor %j', async (cursor) => {
    const microsoft = fakeMicrosoft();
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    await expect(graph.list({ path: '/users', cursor })).rejects.toThrow(ArgumentError);
    expect(microsoft.calls).toEqual([]);
  });

  it('only ever uses a cursor as the query of the path the tool built', async () => {
    const microsoft = fakeMicrosoft();
    const graph = new Graph(testConfig({ fetch: microsoft.fetch }), session);
    await graph.list({ path: '/users', cursor: 'https://evil.example/x' });
    await graph.list({ path: '/users', cursor: '/../../me/messages' });
    for (const call of microsoft.calls) {
      const url = new URL(call.url);
      expect(url.origin).toBe('https://graph.microsoft.com');
      expect(url.pathname).toBe('/v1.0/users');
    }
  });
});

describe('downloads', () => {
  it('follows Graph\'s link without the token', async () => {
    const seen: { url: string; authorization: string | null }[] = [];
    const fetcher = async (url: string, init: RequestInit = {}) => {
      seen.push({ url, authorization: new Headers(init.headers).get('authorization') });
      if (url.startsWith('https://graph.microsoft.com/')) return new Response(null, { status: 302, headers: { Location: 'https://contoso.sharepoint.example/download?tempauth=1' } });
      return new Response('file body', { headers: { 'Content-Type': 'text/plain; charset=utf-8' } });
    };
    const graph = new Graph(testConfig({ fetch: fetcher }), session);
    const file = await graph.download({ path: '/me/drive/items/1/content' });
    expect(new TextDecoder().decode(file.bytes)).toBe('file body');
    expect(file.mimeType).toBe('text/plain');
    expect(seen).toEqual([
      { url: 'https://graph.microsoft.com/v1.0/me/drive/items/1/content', authorization: 'Bearer secret-token' },
      { url: 'https://contoso.sharepoint.example/download?tempauth=1', authorization: null },
    ]);
  });

  it('refuses a link that is not https', async () => {
    const fetcher = async () => new Response(null, { status: 302, headers: { Location: 'http://10.0.0.1/internal' } });
    await expect(new Graph(testConfig({ fetch: fetcher }), session).download({ path: '/x' })).rejects.toMatchObject({ code: 'badLink' });
  });

  it('refuses a file over the limit', async () => {
    const fetcher = async () => new Response('x'.repeat(2000));
    await expect(new Graph(testConfig({ fetch: fetcher }), session).download({ path: '/x' }, 1000)).rejects.toThrow(/larger than/);
  });

  it('passes on a failure to download', async () => {
    await expect(new Graph(testConfig({ fetch: async () => graphFailure(404, 'itemNotFound') }), session).download({ path: '/x' })).rejects.toMatchObject({ status: 404, code: 'itemNotFound' });
  });
});

describe('shaping answers', () => {
  it('removes bookkeeping at every depth and keeps the type', () => {
    expect(clean({ '@odata.context': 'c', a: [{ '@odata.etag': 'e', '@odata.type': '#microsoft.graph.user', b: { '@odata.id': 'i', c: 1 } }] })).toEqual({
      a: [{ '@odata.type': '#microsoft.graph.user', b: { c: 1 } }],
    });
  });

  it('cuts a long list at an item boundary and stays valid JSON', () => {
    const value = { value: Array.from({ length: 100 }, (_, id) => ({ id, text: 'x'.repeat(50) })), nextCursor: 'abc', count: 100 };
    const text = fitToBudget(value, 1000);
    const [json, note] = text.split('\n\n');
    const parsed = JSON.parse(json!);
    expect(parsed.value.length).toBeGreaterThan(5);
    expect(parsed.value.length).toBeLessThan(20);
    expect(parsed.count).toBe(100);
    // The cursor would skip the items that were cut, so it is not offered.
    expect(parsed.nextCursor).toBeUndefined();
    expect(note).toMatch(/showing the first \d+ of 100 items/);
    expect(fitToBudget({ a: 1 }, 1000)).toBe('{"a":1}');
  });

  it('round-trips base64 and refuses what is not base64', () => {
    const bytes = new Uint8Array(100_000).map((_, index) => index % 256);
    expect(fromBase64(toBase64(bytes), 'x')).toEqual(bytes);
    expect(() => fromBase64('data:text/plain;base64,aGk=', 'x')).toThrow(ArgumentError);
    expect(() => fromBase64('a b', 'x')).toThrow(ArgumentError);
  });
});

describe('missingScopes', () => {
  it('knows that broader permissions cover narrower ones', () => {
    expect(missingScopes(['Mail.ReadWrite'], ['Mail.Read'])).toEqual([]);
    expect(missingScopes(['mail.read'], ['Mail.Read'])).toEqual([]);
    expect(missingScopes(['Files.ReadWrite.All'], ['Files.Read.All', 'Files.ReadWrite.All'])).toEqual([]);
    expect(missingScopes(['Calendars.ReadWrite'], ['Calendars.Read'])).toEqual([]);
    expect(missingScopes(['User.ReadWrite.All'], ['User.Read.All', 'User.ReadBasic.All'])).toEqual([]);
    expect(missingScopes(['Directory.Read.All'], ['Group.Read.All', 'User.Read.All', 'RoleManagement.Read.Directory'])).toEqual([]);
  });

  it('reports what is really missing', () => {
    expect(missingScopes(['Mail.Read'], ['Mail.Send', 'Mail.ReadWrite'])).toEqual(['Mail.Send', 'Mail.ReadWrite']);
    expect(missingScopes(['Mail.Read'], ['Mail.Read.Shared'])).toEqual(['Mail.Read.Shared']);
    expect(missingScopes(['Directory.Read.All'], ['User.ReadWrite.All', 'AuditLog.Read.All'])).toEqual(['User.ReadWrite.All', 'AuditLog.Read.All']);
    expect(missingScopes([], ['User.Read'])).toEqual(['User.Read']);
  });
});
