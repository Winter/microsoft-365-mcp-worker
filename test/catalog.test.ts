import { describe, expect, it } from 'vitest';
import { CATEGORIES, TOOLS } from '../src/catalog/index.ts';
import { RISK } from '../src/catalog/risk.ts';
import { ACCESS_CLASSES, atLeast, featureOf, RISK_LEVELS } from '../src/types.ts';

const KNOWN_TYPES = new Set(['string', 'integer', 'number', 'boolean', 'array', 'object']);

function walk(schema: any, where: string, problems: string[]): void {
  if (schema.type !== undefined && !KNOWN_TYPES.has(schema.type)) problems.push(`${where}: type "${schema.type}" is not one the validator knows`);
  if (schema.pattern !== undefined) {
    try {
      new RegExp(schema.pattern);
    } catch {
      problems.push(`${where}: pattern does not compile`);
    }
  }
  if (schema.type === 'array' && !schema.items) problems.push(`${where}: array without items`);
  if (schema.type === 'array' && schema.maxItems === undefined) problems.push(`${where}: array without maxItems`);
  if (schema.type === 'string' && schema.maxLength === undefined && !schema.enum && !schema.format && !schema.pattern) problems.push(`${where}: string without a length limit`);
  if (schema.items) walk(schema.items, `${where}[]`, problems);
  for (const [name, child] of Object.entries(schema.properties ?? {})) walk(child, `${where}.${name}`, problems);
  for (const name of schema.required ?? []) if (!schema.properties?.[name]) problems.push(`${where}: requires "${name}", which it does not declare`);
}

describe('the tool catalogue', () => {
  it('has unique, well-formed tool names', () => {
    const names = TOOLS.map((tool) => tool.name);
    expect(new Set(names).size).toBe(names.length);
    for (const name of names) expect(name).toMatch(/^[a-z][a-z0-9_]{2,62}$/);
    // Names the endpoints keep for their own tools.
    expect(names.filter((name) => name.startsWith('m365_'))).toEqual([]);
  });

  it('keeps every category on one endpoint only', () => {
    const names = CATEGORIES.map((category) => category.name);
    expect(new Set(names).size).toBe(names.length);
    for (const tool of TOOLS) {
      const category = CATEGORIES.find((entry) => entry.name === tool.category);
      expect(category, `${tool.name} is in an unknown category`).toBeDefined();
      expect(category!.profile, `${tool.name} is on the wrong endpoint for its category`).toBe(tool.profile);
    }
    for (const category of CATEGORIES) expect(TOOLS.some((tool) => tool.category === category.name), `${category.name} has no tools`).toBe(true);
  });

  it('gives every tool one access class, a title, a description and argument schemas the validator understands', () => {
    const problems: string[] = [];
    for (const tool of TOOLS) {
      if (!ACCESS_CLASSES.includes(tool.access)) problems.push(`${tool.name}: access "${tool.access}"`);
      if (!tool.title || tool.title.length > 60) problems.push(`${tool.name}: title missing or too long`);
      if (tool.description.length < 20 || tool.description.length > 600) problems.push(`${tool.name}: description is ${tool.description.length} characters`);
      for (const name of tool.required ?? []) if (!tool.input[name]) problems.push(`${tool.name}: requires "${name}", which it does not declare`);
      for (const [name, schema] of Object.entries(tool.input)) {
        if (!schema.description && !schema.enum) problems.push(`${tool.name}.${name}: no description`);
        walk(schema, `${tool.name}.${name}`, problems);
      }
      for (const scope of tool.scopes) if (!/^[A-Za-z-]+(\.[A-Za-z]+)+$/.test(scope)) problems.push(`${tool.name}: scope "${scope}"`);
    }
    expect(problems).toEqual([]);
  });

  it('names the Graph or SharePoint permission of every tool except the generic read', () => {
    expect(TOOLS.filter((tool) => !tool.scopes.length && !tool.sharePointScopes?.length).map((tool) => tool.name)).toEqual(['graph_get']);
    for (const tool of TOOLS.filter((entry) => entry.sharePointScopes)) {
      expect(tool.sharePointScopes!.every((scope) => /^AllSites\.(Read|Write|Manage|FullControl)$/.test(scope)), tool.name).toBe(true);
    }
  });

  it('never classes something that changes Microsoft 365 as read', () => {
    // Read tools may POST only to query endpoints.
    const suspicious = TOOLS.filter((tool) => tool.access === 'read' && /^(.*_)?(create|update|delete|send|set|add|remove|assign|reset|revoke|wipe|retire|lock|reboot|sync|restore|trash|upload|move|copy|reply|forward|respond|dismiss|confirm)(_|$)/.test(tool.name.split('_').slice(1).join('_')));
    expect(suspicious.map((tool) => tool.name)).toEqual([]);
  });

  it('keeps the user endpoint free of tenant-wide administration', () => {
    const userScopes = new Set(TOOLS.filter((tool) => tool.profile === 'user').flatMap((tool) => tool.scopes));
    for (const scope of userScopes) {
      expect(scope, `${scope} is an administrator permission`).not.toMatch(/^(Directory|RoleManagement|AuditLog|Policy|DeviceManagement|Device|Application|Security|Identity|Reports|Organization|Domain|Group|GroupMember|User\.ReadWrite|User\.Read\.All|UserAuthenticationMethod|ThreatHunting|ServiceHealth|ServiceMessage)/);
    }
  });

  it('offers no execute class to everyday users', () => {
    expect(TOOLS.filter((tool) => tool.profile === 'user' && tool.access === 'execute')).toEqual([]);
    expect(new Set(TOOLS.filter((tool) => tool.profile === 'user').map(featureOf)).has('mail.send')).toBe(true);
  });});

describe('risk ratings', () => {
  const ratingOf = new Map(TOOLS.map((tool) => [tool.name, tool.risk]));

  it('rates every tool, and nothing that is not a tool', () => {
    for (const tool of TOOLS) expect(RISK_LEVELS, tool.name).toContain(tool.risk);
    expect(Object.keys(RISK).sort()).toEqual(TOOLS.map((tool) => tool.name).sort());
  });

  it('says why for every high and critical rating, and only for those', () => {
    for (const tool of TOOLS) {
      if (atLeast(tool.risk, 'high')) expect(tool.riskNote?.length ?? 0, tool.name).toBeGreaterThan(30);
      else expect(tool.riskNote, tool.name).toBeUndefined();
    }
  });

  it('keeps the rating consistent with the access class', () => {
    const problems: string[] = [];
    for (const tool of TOOLS) {
      // Reading exposes information to the assistant; on its own it reaches no one and changes nothing.
      if (tool.access === 'read' && atLeast(tool.risk, 'high')) problems.push(`${tool.name}: a read rated ${tool.risk}`);
      // Anything that sends reaches other people and cannot be taken back.
      if (tool.access === 'send' && !atLeast(tool.risk, 'high')) problems.push(`${tool.name}: a send rated ${tool.risk}`);
      if (tool.access === 'execute' && tool.risk === 'low' && tool.name !== 'intune_sync_device') problems.push(`${tool.name}: an execute rated low`);
    }
    expect(problems).toEqual([]);
  });

  it('keeps everyday users away from critical tools', () => {
    expect(TOOLS.filter((tool) => tool.profile === 'user' && tool.risk === 'critical').map((tool) => tool.name)).toEqual([]);
  });

  it.each([
    ['users_reset_password', 'critical'],
    ['roles_assign', 'critical'],
    ['groups_add_members', 'critical'],
    ['intune_wipe_device', 'critical'],
    ['devices_delete', 'critical'],
    ['security_dismiss_user_risk', 'critical'],
    ['mail_create_rule', 'high'],
    ['mail_set_automatic_replies', 'high'],
    ['calendar_create_event', 'high'],
    ['security_update_alert', 'high'],
    ['files_delete', 'high'],
    ['intune_sync_device', 'low'],
    ['mail_create_draft', 'low'],
  ])('rates %s %s', (name, risk) => {
    // Pinned, so lowering one of these is a deliberate change to this test and not an accident.
    expect(ratingOf.get(name)).toBe(risk);
  });
});
