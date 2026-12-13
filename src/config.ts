/**
 * Reads and validates the Worker's settings. Anything missing or malformed is
 * reported as a problem, and the Worker refuses to serve until it is fixed:
 * it is never "open by accident".
 */
import manifestJson from '../permissions.json' with { type: 'json' };
import { TOOLS } from './catalog/index.ts';
import { ManifestError, resolvePermissions, type Permissions } from './permissions.ts';
import { canonicalSite } from './sharepoint.ts';
import type { Profile } from './types.ts';

export interface Env {
  MS365_TENANT_ID?: string;
  MS365_CLIENT_ID?: string;
  MS365_CLIENT_SECRET?: string;
  MS365_ADMIN_CLIENT_ID?: string;
  MS365_ADMIN_CLIENT_SECRET?: string;
  MS365_CONSENT_MODE?: string;
  ADMIN_REQUIRE_DIRECTORY_ROLE?: string | boolean;
  READ_ONLY?: string | boolean;
  MAX_RESPONSE_CHARS?: string | number;
  TOOL_MODE?: string;
  /** The SharePoint sites the "sites" tools may touch, by address, separated by commas, spaces or new lines. */
  SHAREPOINT_SITES?: string;
  /** Development only: stand-ins for Microsoft's sign-in and Graph hosts. */
  MS365_ALLOW_CUSTOM_HOSTS?: string | boolean;
  MS365_LOGIN_URL?: string;
  MS365_GRAPH_URL?: string;
  OAUTH_KV: KVNamespace;
  RATE_LIMITER?: { limit(options: { key: string }): Promise<{ success: boolean }> };
}

/** One Microsoft Entra app registration. */
export interface EntraApp {
  clientId: string;
  clientSecret: string;
}

export interface Config {
  /** Directory (tenant) ID or a verified domain of the one tenant people sign in from. */
  tenant: string;
  loginUrl: string;
  graphUrl: string;
  /** The app registration behind each endpoint. Without an admin app there is no admin endpoint. */
  apps: { user: EntraApp; admin?: EntraApp };
  /**
   * preapproved: every sign-in asks Entra for whatever the app registration has been granted, so
   * nothing prompts for more than an administrator approved. incremental: each sign-in asks only
   * for the Graph permissions of the features the person ticked.
   */
  consentMode: 'preapproved' | 'incremental';
  /** Refuse the admin endpoint to accounts that hold no Microsoft Entra directory role. */
  adminRequiresRole: boolean;
  allowCustomHosts: boolean;
  maxResponseChars: number;
  /** compact: three tools (find, describe, call). full: every enabled tool listed individually. */
  toolMode: 'compact' | 'full';
  permissions: Permissions;
  /**
   * The SharePoint sites the "sites" tools may read and change, as canonical addresses such as
   * https://contoso.sharepoint.com/sites/IT. Every other site is refused, whatever the person's own
   * rights. Empty: the "sites" tools refuse every call.
   */
  sharePointSites: string[];
  /** Test seam: replaces the platform's fetch for calls to Microsoft. */
  fetch?: (input: string, init?: RequestInit) => Promise<Response>;
}

const DEFAULT_MAX_RESPONSE_CHARS = 60_000;
const LOGIN_URL = 'https://login.microsoftonline.com';
const GRAPH_URL = 'https://graph.microsoft.com';

const PLACEHOLDER = /^(change[-_ ]?me|your[-_ ]|<|replace|example|xxx|0{8}-0{4})/i;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const DOMAIN = /^[a-z0-9]([a-z0-9-]*[a-z0-9])?(\.[a-z0-9]([a-z0-9-]*[a-z0-9])?)+$/i;

function parseFlag(value: unknown, name: string, fallback: boolean, problems: string[]): boolean {
  if (value === undefined || value === null || value === '') return fallback;
  if (typeof value === 'boolean') return value;
  const text = String(value).trim().toLowerCase();
  if (['true', '1', 'yes', 'on'].includes(text)) return true;
  if (['false', '0', 'no', 'off'].includes(text)) return false;
  problems.push(`${name} must be true or false`);
  return fallback; // Unreachable in practice: any problem stops the Worker from serving.
}

function text(value: unknown): string {
  return typeof value === 'string' ? value.trim() : '';
}

function secret(value: unknown, name: string, problems: string[]): string {
  const given = text(value);
  if (!given) problems.push(`${name} is not set`);
  else if (PLACEHOLDER.test(given)) problems.push(`${name} still has its placeholder value`);
  return given;
}

function clientId(value: unknown, name: string, problems: string[]): string {
  const given = secret(value, name, problems);
  if (given && !PLACEHOLDER.test(given) && !GUID.test(given)) problems.push(`${name} must be the Application (client) ID of an Entra app registration, a GUID`);
  return given.toLowerCase();
}

/** A stand-in host is accepted for one case only: Microsoft played by a process on this machine, while developing. */
function customHost(value: unknown, name: string, fallback: string, allowed: boolean, problems: string[]): string {
  const given = text(value);
  if (!given) return fallback;
  if (!allowed) {
    problems.push(`${name} is for development against a stand-in and needs MS365_ALLOW_CUSTOM_HOSTS=true`);
    return fallback;
  }
  let url: URL | undefined;
  try {
    url = new URL(given);
  } catch {
    problems.push(`${name} is not a valid URL`);
    return fallback;
  }
  if (!['localhost', '127.0.0.1'].includes(url.hostname) || url.username || url.password || url.search || url.hash || (url.pathname !== '/' && url.pathname !== '')) {
    problems.push(`${name} must be an address on this machine, such as http://localhost:9000`);
    return fallback;
  }
  return url.origin;
}

function sharePointSites(value: unknown, allowLocal: boolean, problems: string[]): string[] {
  const sites: string[] = [];
  for (const entry of text(value).split(/[\s,]+/).filter(Boolean)) {
    const site = canonicalSite(entry, allowLocal);
    if (!site) {
      problems.push(`SHAREPOINT_SITES: "${entry.slice(0, 200)}" is not a SharePoint site address such as https://contoso.sharepoint.com/sites/IT`);
    } else if (!sites.some((known) => known.toLowerCase() === site.toLowerCase())) {
      sites.push(site);
    }
  }
  return sites;
}

export type ConfigResult = { ok: true; config: Config } | { ok: false; problems: string[] };

export function loadConfig(env: Env): ConfigResult {
  const problems: string[] = [];

  const tenant = text(env.MS365_TENANT_ID).toLowerCase();
  if (!tenant) {
    problems.push('MS365_TENANT_ID is not set (your Directory (tenant) ID, from the Entra app registration\'s Overview page)');
  } else if (['common', 'organizations', 'consumers'].includes(tenant)) {
    problems.push(`MS365_TENANT_ID is "${tenant}", which lets accounts from any organization sign in. Set it to your own Directory (tenant) ID`);
  } else if (PLACEHOLDER.test(tenant)) {
    problems.push('MS365_TENANT_ID still has its placeholder value');
  } else if (!GUID.test(tenant) && !DOMAIN.test(tenant)) {
    problems.push('MS365_TENANT_ID must be a Directory (tenant) ID (a GUID) or one of your verified domains, such as contoso.onmicrosoft.com');
  }

  const user: EntraApp = {
    clientId: clientId(env.MS365_CLIENT_ID, 'MS365_CLIENT_ID', problems),
    clientSecret: secret(env.MS365_CLIENT_SECRET, 'MS365_CLIENT_SECRET', problems),
  };

  // The admin endpoint exists only when its own app registration is configured: both values, or neither.
  let admin: EntraApp | undefined;
  const adminId = text(env.MS365_ADMIN_CLIENT_ID);
  const adminSecret = text(env.MS365_ADMIN_CLIENT_SECRET);
  if (adminId || adminSecret) {
    admin = {
      clientId: clientId(env.MS365_ADMIN_CLIENT_ID, 'MS365_ADMIN_CLIENT_ID', problems),
      clientSecret: secret(env.MS365_ADMIN_CLIENT_SECRET, 'MS365_ADMIN_CLIENT_SECRET', problems),
    };
    if (admin.clientId && admin.clientId === user.clientId) {
      problems.push(
        'MS365_ADMIN_CLIENT_ID is the same app registration as MS365_CLIENT_ID. The admin endpoint needs its own, so that tokens issued to everyone never carry administrator permissions',
      );
    }
  }

  if (!env.OAUTH_KV) problems.push('the OAUTH_KV KV namespace binding is missing (see wrangler.jsonc)');

  const allowCustomHosts = parseFlag(env.MS365_ALLOW_CUSTOM_HOSTS, 'MS365_ALLOW_CUSTOM_HOSTS', false, problems);
  const loginUrl = customHost(env.MS365_LOGIN_URL, 'MS365_LOGIN_URL', LOGIN_URL, allowCustomHosts, problems);
  const graphUrl = customHost(env.MS365_GRAPH_URL, 'MS365_GRAPH_URL', GRAPH_URL, allowCustomHosts, problems);

  const readOnly = parseFlag(env.READ_ONLY, 'READ_ONLY', false, problems);
  const adminRequiresRole = parseFlag(env.ADMIN_REQUIRE_DIRECTORY_ROLE, 'ADMIN_REQUIRE_DIRECTORY_ROLE', true, problems);

  let maxResponseChars = DEFAULT_MAX_RESPONSE_CHARS;
  if (env.MAX_RESPONSE_CHARS !== undefined && env.MAX_RESPONSE_CHARS !== '') {
    const parsed = Number(env.MAX_RESPONSE_CHARS);
    if (!Number.isInteger(parsed) || parsed < 1000 || parsed > 2_000_000) {
      problems.push('MAX_RESPONSE_CHARS must be a whole number between 1000 and 2000000');
    } else {
      maxResponseChars = parsed;
    }
  }

  const rawMode = text(env.TOOL_MODE).toLowerCase();
  if (rawMode && rawMode !== 'compact' && rawMode !== 'full') problems.push('TOOL_MODE must be compact or full');
  const toolMode = rawMode === 'full' ? 'full' : 'compact';

  const rawConsent = text(env.MS365_CONSENT_MODE).toLowerCase();
  if (rawConsent && rawConsent !== 'preapproved' && rawConsent !== 'incremental') problems.push('MS365_CONSENT_MODE must be preapproved or incremental');
  const consentMode = rawConsent === 'incremental' ? 'incremental' : 'preapproved';

  const sites = sharePointSites(env.SHAREPOINT_SITES, allowCustomHosts, problems);

  let permissions: Permissions | undefined;
  try {
    permissions = resolvePermissions(manifestJson, TOOLS, { readOnly });
  } catch (error) {
    if (!(error instanceof ManifestError)) throw error;
    problems.push(...error.problems.map((problem) => `permissions.json: ${problem}`));
  }

  if (problems.length || !permissions) return { ok: false, problems };
  return {
    ok: true,
    config: { tenant, loginUrl, graphUrl, apps: { user, ...(admin ? { admin } : {}) }, consentMode, adminRequiresRole, allowCustomHosts, maxResponseChars, toolMode, permissions, sharePointSites: sites },
  };
}

/** The endpoints this deployment serves. */
export function profilesOf(config: Config): Profile[] {
  return config.apps.admin ? ['user', 'admin'] : ['user'];
}

// Settings cannot change within an isolate's lifetime, so they are parsed once per `env` object.
const cache = new WeakMap<object, ConfigResult>();

export function getConfig(env: Env): ConfigResult {
  let result = cache.get(env);
  if (!result) {
    result = loadConfig(env);
    cache.set(env, result);
  }
  return result;
}
