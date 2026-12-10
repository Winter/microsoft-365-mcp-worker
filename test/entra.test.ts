import { describe, expect, it, vi } from 'vitest';
import { authorizeUrl, exchangeCode, graphScopes, readIdToken, refreshTokens, scopesFor, SignInRefused } from '../src/entra.ts';
import { UpstreamError } from '../src/graph.ts';
import { testConfig } from './helpers.ts';

const TENANT = '11111111-2222-4333-8444-555555555555';
const USER_APP = 'aaaaaaaa-1111-4000-8000-000000000001';
const ADMIN_APP = 'aaaaaaaa-1111-4000-8000-000000000002';

function idToken(claims: Record<string, unknown>): string {
  const part = (value: unknown) => Buffer.from(JSON.stringify(value)).toString('base64url');
  return `${part({ alg: 'RS256' })}.${part(claims)}.signature`;
}

const CLAIMS = { aud: USER_APP, tid: TENANT, oid: '00000000-aaaa-4000-8000-00000000a11c', preferred_username: 'alice@contoso.example', name: 'Alice Example' };

/** An Entra token endpoint that answers with `reply` and records what it was sent. */
function entra(reply: () => Response) {
  const posts: { url: string; form: URLSearchParams; redirect: unknown }[] = [];
  const fetcher = async (url: string, init: RequestInit = {}) => {
    posts.push({ url, form: new URLSearchParams(String(init.body)), redirect: init.redirect });
    return reply();
  };
  return { posts, config: testConfig({ fetch: fetcher }) };
}

describe('what a sign-in asks Microsoft for', () => {
  it('asks for whatever was approved on the app registration by default', () => {
    expect(scopesFor(testConfig(), 'user', ['mail.read'])).toBe('openid profile offline_access https://graph.microsoft.com/.default');
  });

  it('asks only for what the ticked features need in incremental mode', () => {
    const scope = scopesFor(testConfig({ consentMode: 'incremental' }), 'user', ['people.read']).split(' ');
    expect(scope).toEqual(['openid', 'profile', 'offline_access', 'People.Read', 'User.Read', 'User.ReadBasic.All']);
    const admin = scopesFor(testConfig({ consentMode: 'incremental' }), 'admin', ['audit.read']);
    expect(admin).toContain('AuditLog.Read.All');
    expect(admin).not.toContain('Mail.');
  });

  it('builds the Microsoft sign-in address for the configured tenant, with PKCE', () => {
    const url = new URL(authorizeUrl(testConfig(), { clientId: USER_APP, clientSecret: 's' }, { redirectUri: 'https://mcp.example/callback', scope: 'openid profile', state: 'st&ate', codeChallenge: 'challenge' }));
    expect(url.origin + url.pathname).toBe(`https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/authorize`);
    expect(Object.fromEntries(url.searchParams)).toEqual({
      client_id: USER_APP,
      response_type: 'code',
      response_mode: 'query',
      redirect_uri: 'https://mcp.example/callback',
      scope: 'openid profile',
      state: 'st&ate',
      code_challenge: 'challenge',
      code_challenge_method: 'S256',
      prompt: 'select_account',
    });
  });

  it('reads the Graph permissions out of a token reply', () => {
    expect(graphScopes('openid profile email offline_access https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/User.Read Mail.Read')).toEqual(['Mail.Read', 'User.Read']);
    expect(graphScopes('https://graph.microsoft.com/.default api://other/thing')).toEqual([]);
    expect(graphScopes(undefined)).toEqual([]);
  });
});

describe('readIdToken', () => {
  const app = { clientId: USER_APP, clientSecret: 's' };

  it('reads who signed in', () => {
    expect(readIdToken(testConfig(), app, idToken(CLAIMS))).toEqual({ id: CLAIMS.oid, tenantId: TENANT, upn: 'alice@contoso.example', name: 'Alice Example' });
  });

  it('refuses a token issued for another app', () => {
    expect(() => readIdToken(testConfig(), app, idToken({ ...CLAIMS, aud: ADMIN_APP }))).toThrow(SignInRefused);
  });

  it('refuses an account from another organization', () => {
    expect(() => readIdToken(testConfig(), app, idToken({ ...CLAIMS, tid: '99999999-2222-4333-8444-555555555555' }))).toThrow(/different organization/);
  });

  it.each([undefined, '', 'nonsense', 'a.b.c', idToken({ ...CLAIMS, oid: undefined }), idToken({ ...CLAIMS, tid: undefined })])('refuses %j', (token) => {
    expect(() => readIdToken(testConfig(), app, token)).toThrow(SignInRefused);
  });

  it('strips control characters from names', () => {
    const user = readIdToken(testConfig(), app, idToken({ ...CLAIMS, name: 'Al\u0000ice\nExample', preferred_username: undefined, upn: 'a@b.example' }));
    expect(user).toMatchObject({ name: 'AliceExample', upn: 'a@b.example' });
  });
});

describe('exchangeCode', () => {
  const input = { code: 'the-code', redirectUri: 'https://mcp.example/callback', codeVerifier: 'verifier' };
  const good = () => Response.json({ access_token: 'at', refresh_token: 'rt', expires_in: 3600, scope: 'openid https://graph.microsoft.com/Mail.Read', id_token: idToken(CLAIMS) });

  it('swaps the code for tokens as the endpoint\'s own app', async () => {
    const { posts, config } = entra(good);
    const before = Date.now();
    const result = await exchangeCode(config, 'user', input);
    expect(result.user.upn).toBe('alice@contoso.example');
    expect(result.tokens).toMatchObject({ accessToken: 'at', refreshToken: 'rt', scopes: ['Mail.Read'] });
    expect(result.tokens.expiresAt).toBeGreaterThanOrEqual(before + 3_600_000);
    expect(posts[0]!.url).toBe(`https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token`);
    expect(Object.fromEntries(posts[0]!.form)).toEqual({
      grant_type: 'authorization_code',
      code: 'the-code',
      redirect_uri: 'https://mcp.example/callback',
      code_verifier: 'verifier',
      client_id: USER_APP,
      client_secret: 'user-secret',
    });
    expect(posts[0]!.redirect).toBe('manual');
  });

  it('uses the admin app for the admin endpoint, and refuses its token at the other', async () => {
    const adminToken = () => Response.json({ access_token: 'at', refresh_token: 'rt', id_token: idToken({ ...CLAIMS, aud: ADMIN_APP }) });
    const admin = entra(adminToken);
    await exchangeCode(admin.config, 'admin', input);
    expect(admin.posts[0]!.form.get('client_id')).toBe(ADMIN_APP);
    expect(admin.posts[0]!.form.get('client_secret')).toBe('admin-secret');
    await expect(exchangeCode(entra(adminToken).config, 'user', input)).rejects.toThrow(SignInRefused);
  });

  it('explains a setup mistake without repeating Microsoft\'s free text', async () => {
    const { config } = entra(() => Response.json({ error: 'invalid_client', error_description: 'AADSTS7000215: Invalid client secret for app <secret detail>', error_codes: [7000215] }, { status: 401 }));
    const error = await exchangeCode(config, 'user', input).catch((caught) => caught);
    expect(error).toBeInstanceOf(SignInRefused);
    expect(error.message).toContain('HTTP 401, invalid_client, AADSTS7000215');
    expect(error.message).toContain('the client secret is wrong');
    expect(error.message).toContain('MS365_CLIENT_ID and MS365_CLIENT_SECRET');
    expect(error.message).not.toContain('secret detail');
  });

  it('refuses a sign-in that could not stay signed in', async () => {
    const { config } = entra(() => Response.json({ access_token: 'at', id_token: idToken(CLAIMS) }));
    await expect(exchangeCode(config, 'user', input)).rejects.toThrow(/no refresh token/);
  });

  it('treats an outage as temporary, and never follows a redirect', async () => {
    await expect(exchangeCode(entra(() => new Response('busy', { status: 503 })).config, 'user', input)).rejects.toThrow(/Try again in a minute/);
    const redirect = await exchangeCode(entra(() => new Response(null, { status: 302, headers: { Location: 'https://evil.example/' } })).config, 'user', input).catch((caught) => caught);
    expect(redirect).toBeInstanceOf(UpstreamError);
    expect(redirect).not.toBeInstanceOf(SignInRefused);
  });
});

describe('refreshTokens', () => {
  const current = { accessToken: 'old', refreshToken: 'rt-1', expiresAt: 0, scopes: ['Mail.Read'] };

  it('renews, keeps the old refresh token when none comes back, and keeps known scopes', async () => {
    const { posts, config } = entra(() => Response.json({ access_token: 'new', expires_in: 600 }));
    const tokens = await refreshTokens(config, 'user', current, 'openid offline_access');
    expect(tokens).toMatchObject({ accessToken: 'new', refreshToken: 'rt-1', scopes: ['Mail.Read'] });
    expect(Object.fromEntries(posts[0]!.form)).toMatchObject({ grant_type: 'refresh_token', refresh_token: 'rt-1', scope: 'openid offline_access', client_id: USER_APP });
  });

  it('takes a rotated refresh token and the scopes Microsoft now reports', async () => {
    const { config } = entra(() => Response.json({ access_token: 'new', refresh_token: 'rt-2', scope: 'Mail.Read Mail.Send' }));
    expect(await refreshTokens(config, 'user', current, 's')).toMatchObject({ refreshToken: 'rt-2', scopes: ['Mail.Read', 'Mail.Send'] });
  });

  it('ends the sign-in only when Microsoft says the grant is over', async () => {
    for (const code of ['invalid_grant', 'interaction_required']) {
      const { config } = entra(() => Response.json({ error: code, error_codes: [50173] }, { status: 400 }));
      await expect(refreshTokens(config, 'user', current, 's')).rejects.toBeInstanceOf(SignInRefused);
    }
  });

  it('keeps the sign-in through an outage or a setup problem', async () => {
    const quiet = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const outage = await refreshTokens(entra(() => new Response('x', { status: 500 })).config, 'user', current, 's').catch((caught) => caught);
      expect(outage).toBeInstanceOf(UpstreamError);
      expect(outage).not.toBeInstanceOf(SignInRefused);
      const expired = await refreshTokens(entra(() => Response.json({ error: 'invalid_client', error_codes: [7000222] }, { status: 401 })).config, 'user', current, 's').catch((caught) => caught);
      expect(expired).toBeInstanceOf(UpstreamError);
      expect(expired).not.toBeInstanceOf(SignInRefused);
      expect(expired.message).toContain('the client secret has expired');
      const offline = await refreshTokens(testConfig({ fetch: async () => { throw new Error('socket hang up'); } }), 'user', current, 's').catch((caught) => caught);
      expect(offline).toBeInstanceOf(UpstreamError);
      expect(offline).not.toBeInstanceOf(SignInRefused);
      expect(offline.message).not.toContain('socket');
    } finally {
      quiet.mockRestore();
    }
  });
});
