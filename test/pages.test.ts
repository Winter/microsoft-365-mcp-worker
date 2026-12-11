import type { ConsentDescription } from '@cloudflare/workers-oauth-provider';
import { describe, expect, it } from 'vitest';
import { consentPage } from '../src/pages.ts';
import { EVERYTHING, testConfig } from './helpers.ts';

const DETAILS: ConsentDescription = {
  clientId: 'client-1',
  clientName: 'Claude <script>',
  redirectUri: 'https://claude.ai/api/mcp/auth_callback',
  redirectHost: 'claude.ai',
  redirectIsLoopback: false,
  scope: [],
};

async function render(profile: 'user' | 'admin', manifest: unknown = EVERYTHING): Promise<string> {
  const response = consentPage({ details: DETAILS, profile, handle: 'h', returnQuery: 'q', config: testConfig({ manifest }), headers: new Headers() });
  return response.text();
}

describe('the consent page', () => {
  it('shows each feature with its tool count and highest risk, and ticks only reading', async () => {
    const html = await render('user');
    expect(html).toMatch(/value="mail.read" checked> read <span>\(8, <span class="risk-medium">medium<\/span>\)<\/span>/);
    expect(html).toMatch(/value="mail.send"> send <span>\(4, <span class="risk-high">high<\/span>\)<\/span>/);
    expect(html).toMatch(/value="people.read" checked> read <span>\(4, <span class="risk-low">low<\/span>\)<\/span>/);
    expect(html.match(/ checked>/g)!.length).toBe((html.match(/value="\w+\.read"/g) ?? []).length);
    expect(html).toContain('<dt class="risk-high">high</dt>');
    expect(html).not.toContain('<dt class="risk-critical">');
    expect(html).not.toContain('<script>');
  });

  it('explains critical risk where a critical tool is on offer', async () => {
    const html = await render('admin');
    expect(html).toMatch(/value="users.execute"> execute <span>\(\d+, <span class="risk-critical">critical<\/span>\)<\/span>/);
    expect(html).toContain('<dt class="risk-critical">critical</dt>');
  });

  it('rates a feature only by the tools the manifest leaves on', async () => {
    const manifest = { version: 1, user: { categories: { mail: ['read', 'write'] }, tools: { mail_create_rule: false, mail_set_automatic_replies: false } }, admin: { categories: {} } };
    const html = await render('user', manifest);
    expect(html).toMatch(/value="mail.write"> write <span>\(8, <span class="risk-medium">medium<\/span>\)<\/span>/);
    expect(html).not.toContain('Risk levels');
  });
});
