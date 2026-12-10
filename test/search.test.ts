import { describe, expect, it } from 'vitest';
import { TOOLS } from '../src/catalog/index.ts';
import { searchTools } from '../src/search.ts';

const names = (query: string, profile: 'user' | 'admin' = 'user') => searchTools(query, profile).hits.map((hit) => hit.name);
const profileOf = new Map(TOOLS.map((tool) => [tool.name, tool.profile]));

describe('searchTools', () => {
  it.each([
    ['search mail', 'mail_search'],
    ['send an email', 'mail_send'],
    ['out of office', 'mail_set_automatic_replies'],
    ['create meeting', 'calendar_create_event'],
    ['free time', 'calendar_find_meeting_times'],
    ['upload file', 'files_upload'],
    ['sharepoint search', 'files_search'],
    ['teams chat message', 'teams_send_chat_message'],
    ['my profile', 'profile_get_me'],
  ])('finds the user tool for %j', (query, expected) => {
    expect(names(query).slice(0, 4)).toContain(expected);
  });

  it.each([
    ['disabled users', 'users_list'],
    ['reset password', 'users_reset_password'],
    ['sign-in log', 'audit_list_sign_ins'],
    ['failed logins', 'audit_list_sign_ins'],
    ['wipe lost device', 'intune_wipe_device'],
    ['conditional access', 'policies_list_conditional_access'],
    ['global administrators', 'roles_list_assignments'],
    ['licences', 'tenant_list_licenses'],
    ['service outage', 'service_list_health'],
  ])('finds the admin tool for %j', (query, expected) => {
    expect(names(query, 'admin').slice(0, 5)).toContain(expected);
  });

  it('never crosses the endpoints', () => {
    for (const query of ['users', 'mail', 'device', 'search', 'list', 'delete', 'password']) {
      for (const name of names(query, 'user')) expect(profileOf.get(name), `${query} -> ${name}`).toBe('user');
      for (const name of names(query, 'admin')) expect(profileOf.get(name), `${query} -> ${name}`).toBe('admin');
    }
    expect(names('reset password', 'user')).not.toContain('users_reset_password');
    expect(names('wipe', 'user')).toEqual([]);
  });

  it('finds a tool by its exact name', () => {
    expect(names('mail_get_message')[0]).toBe('mail_get_message');
    expect(names('graph_get', 'admin')[0]).toBe('graph_get');
  });

  it('forgives a typo and says what it searched for', () => {
    const result = searchTools('calender', 'user');
    expect(result.corrections[0]).toMatchObject({ from: 'calender' });
    expect(result.corrections[0]!.to).toContain('calendar');
    expect(result.hits.some((hit) => hit.name.startsWith('calendar_'))).toBe(true);
  });

  it('returns nothing for nonsense, quickly, whatever is typed', () => {
    expect(searchTools('qzxjkvw', 'user').hits).toEqual([]);
    expect(searchTools('', 'user')).toMatchObject({ hits: [], terms: 0 });
    const started = Date.now();
    searchTools(`${'zzzz '.repeat(5000)} ${'a'.repeat(100_000)}`, 'admin');
    expect(Date.now() - started).toBeLessThan(500);
  });
});
