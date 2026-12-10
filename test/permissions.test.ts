import { describe, expect, it } from 'vitest';
import manifestJson from '../permissions.json' with { type: 'json' };
import { TOOLS } from '../src/catalog/index.ts';
import { graphScopesFor, isCallable, ManifestError, resolvePermissions } from '../src/permissions.ts';
import { EVERYTHING } from './helpers.ts';

const NOTHING = { version: 1, user: { categories: {} }, admin: { categories: {} } };

function problemsOf(manifest: unknown): string[] {
  try {
    resolvePermissions(manifest, TOOLS);
  } catch (error) {
    if (error instanceof ManifestError) return error.problems;
    throw error;
  }
  return [];
}

describe('resolvePermissions', () => {
  it('denies everything that is not listed', () => {
    const permissions = resolvePermissions(NOTHING, TOOLS);
    expect([...permissions.tools.values()].filter((entry) => entry.enabled)).toEqual([]);
    expect(permissions.features).toEqual({ user: [], admin: [] });
    expect(permissions.tools.get('mail_search')!.reason).toBe('category "mail" is not listed');
  });

  it('allows the access classes listed for a category, and no others', () => {
    const permissions = resolvePermissions({ ...NOTHING, user: { categories: { mail: ['read', 'write'] } } }, TOOLS);
    expect(permissions.tools.get('mail_search')).toMatchObject({ enabled: true, reason: 'user.categories.mail allows "read"' });
    expect(permissions.tools.get('mail_create_draft')!.enabled).toBe(true);
    expect(permissions.tools.get('mail_send')).toMatchObject({ enabled: false, reason: 'user.categories.mail does not allow "send"' });
    expect(permissions.tools.get('calendar_list_events')!.enabled).toBe(false);
    expect(permissions.features.user).toEqual(['mail.read', 'mail.write']);
  });

  it('uses "*" only for categories that are not listed, and only in its own endpoint', () => {
    const permissions = resolvePermissions({ version: 1, user: { categories: { '*': ['read'], mail: 'none' } }, admin: { categories: {} } }, TOOLS);
    expect(permissions.tools.get('mail_search')!.enabled).toBe(false);
    expect(permissions.tools.get('calendar_list_events')).toMatchObject({ enabled: true, reason: 'user.categories.* allows "read"' });
    expect(permissions.tools.get('calendar_create_event')!.enabled).toBe(false);
    expect(permissions.tools.get('users_list')!.enabled).toBe(false);
  });

  it('lets a tool rule override its category, either way', () => {
    const permissions = resolvePermissions(
      { version: 1, user: { categories: { mail: ['read'] }, tools: { mail_search: false, mail_send: true } }, admin: { categories: {} } },
      TOOLS,
    );
    expect(permissions.tools.get('mail_search')).toMatchObject({ enabled: false, reason: 'user.tools.mail_search is false' });
    expect(permissions.tools.get('mail_send')!.enabled).toBe(true);
    expect(permissions.features.user).toContain('mail.send');
  });

  it('puts READ_ONLY above everything', () => {
    const permissions = resolvePermissions({ ...EVERYTHING, user: { categories: { '*': 'all' }, tools: { mail_send: true } } }, TOOLS, { readOnly: true });
    for (const entry of permissions.tools.values()) expect(entry.enabled).toBe(entry.tool.access === 'read');
    expect(permissions.tools.get('mail_send')!.reason).toMatch(/^READ_ONLY is on/);
    expect(permissions.features.user.every((feature) => feature.endsWith('.read'))).toBe(true);
    expect(permissions.readOnly).toBe(true);
  });

  it.each([
    [null, 'the file must contain a JSON object'],
    [[], 'the file must contain a JSON object'],
    [{ ...NOTHING, version: 2 }, '"version" must be 1'],
    [{ version: 1, user: { categories: {} } }, '"admin" is required and must be an object with "categories"'],
    [{ ...NOTHING, usr: {} }, 'unknown setting "usr". Did you mean "user"?'],
    [{ ...NOTHING, user: { categories: { mial: ['read'] } } }, 'user: unknown category "mial". Did you mean "mail"?'],
    [{ ...NOTHING, user: { categories: { users: ['read'] } } }, 'user: unknown category "users".'],
    [{ ...NOTHING, user: { categories: { mail: ['reed'] } } }, 'user.categories.mail contains "reed"; allowed values are read, write, send, delete, execute'],
    [{ ...NOTHING, user: { categories: { mail: 'read' } } }, 'user.categories.mail must be "none", "all" or a list such as ["read", "write"]'],
    [{ ...NOTHING, user: { categories: {}, tools: { mail_serch: true } } }, 'user: unknown tool "mail_serch". Did you mean "mail_search"?'],
    [{ ...NOTHING, user: { categories: {}, tools: { users_list: true } } }, 'user.tools: "users_list" belongs under "admin"'],
    [{ ...NOTHING, user: { categories: {}, tools: { mail_search: 'yes' } } }, 'user.tools.mail_search must be true or false'],
    [{ ...NOTHING, user: { categories: {}, tool: {} } }, 'user: unknown setting "tool". Did you mean "tools"?'],
    [{ ...NOTHING, user: {} }, 'user.categories is required and must be an object'],
  ])('rejects %j', (manifest, problem) => {
    expect(problemsOf(manifest)).toContain(problem);
  });

  it('reports every problem at once', () => {
    expect(problemsOf({ version: 3, user: { categories: { nope: 'all' } }, admin: { categories: { users: ['x'] } } })).toHaveLength(3);
  });
});

describe('the shipped permissions.json', () => {
  const permissions = resolvePermissions(manifestJson, TOOLS);

  it('lets people use everything of their own', () => {
    const user = [...permissions.tools.values()].filter((entry) => entry.tool.profile === 'user');
    expect(user.every((entry) => entry.enabled)).toBe(true);
  });

  it('gives the admin endpoint read tools only', () => {
    const admin = [...permissions.tools.values()].filter((entry) => entry.tool.profile === 'admin');
    expect(admin.length).toBeGreaterThan(50);
    for (const entry of admin) expect(entry.enabled, entry.tool.name).toBe(entry.tool.access === 'read');
    expect(permissions.features.admin.every((feature) => feature.endsWith('.read'))).toBe(true);
  });
});

describe('isCallable', () => {
  const permissions = resolvePermissions({ ...NOTHING, user: { categories: { mail: ['read'] } } }, TOOLS);

  it('needs both the manifest and the grant', () => {
    expect(isCallable(permissions.tools.get('mail_search')!, ['mail.read'])).toBe(true);
    expect(isCallable(permissions.tools.get('mail_search')!, ['mail.write', 'calendar.read'])).toBe(false);
    expect(isCallable(permissions.tools.get('mail_send')!, ['mail.send'])).toBe(false);
  });
});

describe('graphScopesFor', () => {
  const permissions = resolvePermissions(EVERYTHING, TOOLS);

  it('asks only for what the ticked features need', () => {
    expect(graphScopesFor(permissions, 'user', ['people.read'])).toEqual(['People.Read', 'User.Read', 'User.ReadBasic.All']);
    expect(graphScopesFor(permissions, 'user', [])).toEqual(['User.Read']);
    const mail = graphScopesFor(permissions, 'user', ['mail.read']);
    expect(mail).toContain('Mail.Read');
    expect(mail).not.toContain('Mail.Send');
  });

  it('never mixes the endpoints', () => {
    const user = graphScopesFor(permissions, 'user');
    const admin = graphScopesFor(permissions, 'admin');
    expect(user).not.toContain('AuditLog.Read.All');
    expect(user.filter((scope) => /DeviceManagement|RoleManagement|Directory\./.test(scope))).toEqual([]);
    expect(admin).not.toContain('Mail.Read');
    expect(admin).not.toContain('Files.ReadWrite.All');
  });

  it('leaves out the permissions of tools that are switched off', () => {
    const readOnly = resolvePermissions(EVERYTHING, TOOLS, { readOnly: true });
    expect(graphScopesFor(readOnly, 'user')).not.toContain('Mail.Send');
    expect(graphScopesFor(readOnly, 'admin').filter((scope) => scope.includes('ReadWrite'))).toEqual([]);
  });
});
