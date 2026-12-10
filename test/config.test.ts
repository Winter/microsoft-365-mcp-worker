import { describe, expect, it } from 'vitest';
import { loadConfig, profilesOf, type Env } from '../src/config.ts';

const BASE = {
  MS365_TENANT_ID: '11111111-2222-4333-8444-555555555555',
  MS365_CLIENT_ID: 'AAAAAAAA-1111-4000-8000-000000000001',
  MS365_CLIENT_SECRET: 'abc~secret',
  OAUTH_KV: {},
} as unknown as Env;

const load = (extra: Record<string, unknown> = {}) => loadConfig({ ...BASE, ...extra } as Env);

function problems(extra: Record<string, unknown>): string[] {
  const result = load(extra);
  return result.ok ? [] : result.problems;
}

describe('loadConfig', () => {
  it('needs only the tenant and the everyday app, and defaults to the careful choices', () => {
    const result = load();
    if (!result.ok) throw new Error(result.problems.join('; '));
    expect(result.config).toMatchObject({
      tenant: '11111111-2222-4333-8444-555555555555',
      loginUrl: 'https://login.microsoftonline.com',
      graphUrl: 'https://graph.microsoft.com',
      apps: { user: { clientId: 'aaaaaaaa-1111-4000-8000-000000000001', clientSecret: 'abc~secret' } },
      consentMode: 'preapproved',
      adminRequiresRole: true,
      toolMode: 'compact',
      maxResponseChars: 60_000,
    });
    expect(result.config.permissions.readOnly).toBe(false);
    expect(profilesOf(result.config)).toEqual(['user']);
  });

  it('serves the admin endpoint only when its own app is configured', () => {
    const result = load({ MS365_ADMIN_CLIENT_ID: 'aaaaaaaa-1111-4000-8000-000000000002', MS365_ADMIN_CLIENT_SECRET: 'admin~secret' });
    if (!result.ok) throw new Error(result.problems.join('; '));
    expect(profilesOf(result.config)).toEqual(['user', 'admin']);
  });

  it('refuses half an admin app, and the same app twice', () => {
    expect(problems({ MS365_ADMIN_CLIENT_ID: 'aaaaaaaa-1111-4000-8000-000000000002' })).toEqual(['MS365_ADMIN_CLIENT_SECRET is not set']);
    expect(problems({ MS365_ADMIN_CLIENT_SECRET: 'x' })).toEqual(['MS365_ADMIN_CLIENT_ID is not set']);
    expect(problems({ MS365_ADMIN_CLIENT_ID: 'aaaaaaaa-1111-4000-8000-000000000001', MS365_ADMIN_CLIENT_SECRET: 'x' })[0]).toMatch(/same app registration/);
  });

  it.each(['common', 'organizations', 'consumers', 'Common'])('refuses the multi-tenant authority %s', (tenant) => {
    expect(problems({ MS365_TENANT_ID: tenant })[0]).toMatch(/any organization/);
  });

  it('accepts a verified domain as the tenant, and nothing that could change the URL', () => {
    expect(load({ MS365_TENANT_ID: 'Contoso.onmicrosoft.com' }).ok).toBe(true);
    for (const tenant of ['contoso', 'a/b', 'x.example/../common', 'x y.example', '']) expect(load({ MS365_TENANT_ID: tenant }).ok, tenant).toBe(false);
  });

  it('refuses missing values and placeholders', () => {
    expect(problems({ MS365_CLIENT_ID: '' })).toEqual(['MS365_CLIENT_ID is not set']);
    expect(problems({ MS365_CLIENT_ID: 'not-a-guid' })[0]).toMatch(/GUID/);
    expect(problems({ MS365_CLIENT_SECRET: 'change-me' })).toEqual(['MS365_CLIENT_SECRET still has its placeholder value']);
    expect(problems({ MS365_CLIENT_SECRET: '<secret>' })).toEqual(['MS365_CLIENT_SECRET still has its placeholder value']);
    expect(problems({ MS365_TENANT_ID: '00000000-0000-0000-0000-000000000000' })).toEqual(['MS365_TENANT_ID still has its placeholder value']);
    expect(problems({ OAUTH_KV: undefined })[0]).toMatch(/OAUTH_KV/);
  });

  it('reads the switches strictly', () => {
    const result = load({ READ_ONLY: 'true', TOOL_MODE: 'full', MS365_CONSENT_MODE: 'incremental', ADMIN_REQUIRE_DIRECTORY_ROLE: 'false', MAX_RESPONSE_CHARS: '20000' });
    if (!result.ok) throw new Error(result.problems.join('; '));
    expect(result.config).toMatchObject({ toolMode: 'full', consentMode: 'incremental', adminRequiresRole: false, maxResponseChars: 20_000 });
    expect(result.config.permissions.readOnly).toBe(true);
    expect(problems({ READ_ONLY: 'maybe' })).toEqual(['READ_ONLY must be true or false']);
    expect(problems({ TOOL_MODE: 'tiny' })).toEqual(['TOOL_MODE must be compact or full']);
    expect(problems({ MS365_CONSENT_MODE: 'auto' })).toEqual(['MS365_CONSENT_MODE must be preapproved or incremental']);
    expect(problems({ MAX_RESPONSE_CHARS: '12' })[0]).toMatch(/between 1000 and 2000000/);
    expect(problems({ ADMIN_REQUIRE_DIRECTORY_ROLE: 'nope' })).toEqual(['ADMIN_REQUIRE_DIRECTORY_ROLE must be true or false']);
  });

  it('only ever talks to Microsoft, unless a local stand-in is explicitly allowed', () => {
    expect(problems({ MS365_GRAPH_URL: 'http://localhost:9000' })[0]).toMatch(/MS365_ALLOW_CUSTOM_HOSTS/);
    expect(problems({ MS365_LOGIN_URL: 'https://login.evil.example' })[0]).toMatch(/MS365_ALLOW_CUSTOM_HOSTS/);
    expect(problems({ MS365_ALLOW_CUSTOM_HOSTS: 'true', MS365_GRAPH_URL: 'https://graph.evil.example' })[0]).toMatch(/on this machine/);
    expect(problems({ MS365_ALLOW_CUSTOM_HOSTS: 'true', MS365_GRAPH_URL: 'http://user:pw@localhost:9000' })[0]).toMatch(/on this machine/);
    expect(problems({ MS365_ALLOW_CUSTOM_HOSTS: 'true', MS365_GRAPH_URL: 'http://localhost:9000/path' })[0]).toMatch(/on this machine/);
    const result = load({ MS365_ALLOW_CUSTOM_HOSTS: 'true', MS365_GRAPH_URL: 'http://localhost:9000/', MS365_LOGIN_URL: 'http://127.0.0.1:9001' });
    if (!result.ok) throw new Error(result.problems.join('; '));
    expect(result.config).toMatchObject({ graphUrl: 'http://localhost:9000', loginUrl: 'http://127.0.0.1:9001' });
  });

  it('reports every problem together', () => {
    expect(problems({ MS365_TENANT_ID: '', MS365_CLIENT_ID: '', MS365_CLIENT_SECRET: '', TOOL_MODE: 'x' })).toHaveLength(4);
  });
});
