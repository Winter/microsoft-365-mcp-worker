/**
 * Signs a person in with Microsoft Entra ID (authorization code grant with PKCE, as a
 * confidential client) and keeps that sign-in alive. Tokens issued here are that person's own
 * delegated tokens: Graph applies their permissions to every call.
 */
import type { Config, EntraApp } from './config.ts';
import { readText, UpstreamError, type FetchLike } from './graph.ts';
import { graphScopesFor } from './permissions.ts';
import type { Profile } from './types.ts';

const REQUEST_TIMEOUT_MS = 25_000;
/** Named in full so a request for "everything approved" can only ever mean Microsoft Graph. */
const GRAPH_DEFAULT_SCOPE = 'https://graph.microsoft.com/.default';
const OIDC_SCOPES = ['openid', 'profile', 'offline_access'];

/** Entra said no to a sign-in or to renewing one: trying the same thing again cannot work. Safe to show to the caller. */
export class SignInRefused extends UpstreamError {}

/** One person's Graph tokens. Kept only with their sign-in, which the OAuth library encrypts. */
export interface GraphTokens {
  accessToken: string;
  refreshToken: string;
  /** When the access token stops working, in milliseconds since 1970. */
  expiresAt: number;
  /** The Graph permissions Entra granted, e.g. ["Mail.Read", "User.Read"]. */
  scopes: string[];
}

/** Who signed in, from the ID token Entra issued to this server. */
export interface SignedInUser {
  /** Object ID of the account in the tenant. */
  id: string;
  tenantId: string;
  upn: string;
  name: string;
}

export function appFor(config: Config, profile: Profile): EntraApp {
  const app = config.apps[profile];
  if (!app) throw new Error(`no Entra app is configured for the ${profile} endpoint`);
  return app;
}

/**
 * The scopes one sign-in asks Entra for. offline_access is what makes Entra issue a refresh
 * token; openid and profile make it say who signed in.
 */
export function scopesFor(config: Config, profile: Profile, features: readonly string[]): string {
  const graph = config.consentMode === 'preapproved' ? [GRAPH_DEFAULT_SCOPE] : graphScopesFor(config.permissions, profile, features);
  return [...OIDC_SCOPES, ...graph].join(' ');
}

interface TokenReply {
  status: number;
  ok: boolean;
  /** The JSON Entra answered with, or undefined when it was not JSON. */
  payload: any;
}

function tokenUrl(config: Config): string {
  return `${config.loginUrl}/${encodeURIComponent(config.tenant)}/oauth2/v2.0/token`;
}

function describeFailure(error: unknown): string {
  if (error instanceof Error && (error.name === 'TimeoutError' || error.name === 'AbortError')) return 'timed out';
  console.error(JSON.stringify({ event: 'upstream_failure', message: error instanceof Error ? error.message : String(error) }));
  return 'network error';
}

/** One POST to Entra's token endpoint, as one of this server's app registrations. */
async function postToken(config: Config, app: EntraApp, form: Record<string, string>): Promise<TokenReply> {
  // Held in a local so the platform's fetch is never called as a method of `config`.
  const fetcher: FetchLike = config.fetch ?? fetch;
  const body = new URLSearchParams({ ...form, client_id: app.clientId, client_secret: app.clientSecret });
  let response: Response;
  try {
    response = await fetcher(tokenUrl(config), {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded', Accept: 'application/json' },
      body: body.toString(),
      // Never follow a redirect with the client secret in hand. (Workers has no redirect: 'error'.)
      redirect: 'manual',
      signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });
  } catch (error) {
    throw new UpstreamError(`Could not reach Microsoft to sign in (${describeFailure(error)}).`);
  }
  if (response.status >= 300 && response.status < 400) {
    await response.body?.cancel().catch(() => {});
    throw new UpstreamError(`Microsoft answered the sign-in with a redirect (HTTP ${response.status}), which this server does not follow.`);
  }
  const text = await readText(response, 256 * 1024);
  let payload: any;
  try {
    payload = JSON.parse(text.text);
  } catch {
    payload = undefined;
  }
  return { status: response.status, ok: response.ok && typeof payload?.access_token === 'string', payload };
}

/** The OAuth error code Entra answered with, if it gave one that looks like a code. */
function errorCode(reply: TokenReply): string | undefined {
  const code = reply.payload?.error;
  return typeof code === 'string' && /^[a-z_]{1,40}$/.test(code) ? code : undefined;
}

/** Entra's own numbered error codes (AADSTS…), which an administrator can look up. */
function entraCodes(reply: TokenReply): string[] {
  const codes = reply.payload?.error_codes;
  return Array.isArray(codes) ? codes.filter((code) => Number.isInteger(code) && code > 0).slice(0, 3).map((code) => `AADSTS${code}`) : [];
}

/**
 * What Entra said went wrong, for an error message: its status, error code and AADSTS numbers.
 * Its free-text description is left out, because these messages reach the MCP client.
 */
function refusal(reply: TokenReply): string {
  return [`HTTP ${reply.status}`, errorCode(reply), ...entraCodes(reply)].filter(Boolean).join(', ');
}

function lifetimeMs(payload: any): number {
  const seconds = Number(payload?.expires_in);
  return (Number.isFinite(seconds) && seconds > 0 ? seconds : 3600) * 1000;
}

/** The Graph permission names in a token reply's "scope", without the resource prefix or the sign-in scopes. */
export function graphScopes(scope: unknown): string[] {
  if (typeof scope !== 'string') return [];
  const names = scope
    .split(/\s+/)
    .filter(Boolean)
    .map((entry) => entry.replace(/^https:\/\/graph\.microsoft\.com\//i, ''))
    .filter((entry) => !['openid', 'profile', 'email', 'offline_access', '.default'].includes(entry.toLowerCase()) && !/^[a-z][a-z0-9+.-]*:\/\//i.test(entry));
  return [...new Set(names)].sort();
}

export interface AuthorizeRequest {
  /** This server's own callback address, exactly as saved on the Entra app registration. */
  redirectUri: string;
  scope: string;
  state: string;
  codeChallenge: string;
}

/** Where to send a browser so the person signs in with Microsoft and approves this server. */
export function authorizeUrl(config: Config, app: EntraApp, request: AuthorizeRequest): string {
  const query = {
    client_id: app.clientId,
    response_type: 'code',
    response_mode: 'query',
    redirect_uri: request.redirectUri,
    scope: request.scope,
    state: request.state,
    code_challenge: request.codeChallenge,
    code_challenge_method: 'S256',
    // Always let the person choose which account connects, even when the browser is signed in to one.
    prompt: 'select_account',
  };
  const search = Object.entries(query).map(([name, value]) => `${name}=${encodeURIComponent(value)}`).join('&');
  return `${config.loginUrl}/${encodeURIComponent(config.tenant)}/oauth2/v2.0/authorize?${search}`;
}

function tokensFrom(payload: any, refreshToken: string, previousScopes: string[]): GraphTokens {
  const scopes = graphScopes(payload.scope);
  return {
    accessToken: payload.access_token,
    refreshToken,
    expiresAt: Date.now() + lifetimeMs(payload),
    scopes: scopes.length ? scopes : previousScopes,
  };
}

/** Entra is struggling, not refusing: the same request may work in a minute. */
function isTemporary(reply: TokenReply): boolean {
  return reply.status >= 500 || reply.status === 429 || reply.status === 408 || errorCode(reply) === 'temporarily_unavailable';
}

function decodeSegment(segment: string): any {
  const base64 = segment.replace(/-/g, '+').replace(/_/g, '/');
  const binary = atob(base64 + '='.repeat((4 - (base64.length % 4)) % 4));
  const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0));
  return JSON.parse(new TextDecoder().decode(bytes));
}

function printable(value: unknown, limit: number): string {
  // eslint-disable-next-line no-control-regex
  return typeof value === 'string' ? value.replace(/[\u0000-\u001f\u007f]/g, '').slice(0, limit) : '';
}

/**
 * Reads who signed in from the ID token. Its signature is not checked: it came straight from
 * Entra's token endpoint over TLS, in answer to this server's own code and client secret, which
 * OpenID Connect accepts in place of a signature check. What is checked is that it was issued
 * for this app registration and, when the tenant is configured by ID, for this tenant.
 */
export function readIdToken(config: Config, app: EntraApp, idToken: unknown): SignedInUser {
  let claims: any;
  try {
    claims = decodeSegment(String(idToken).split('.')[1] ?? '');
  } catch {
    throw new SignInRefused('Microsoft signed you in but did not say who you are, so this server cannot continue.');
  }
  const id = printable(claims?.oid, 64);
  const tenantId = printable(claims?.tid, 64).toLowerCase();
  if (!id || !tenantId || String(claims?.aud).toLowerCase() !== app.clientId) {
    throw new SignInRefused('Microsoft signed you in but did not say who you are, so this server cannot continue.');
  }
  if (/^[0-9a-f-]{36}$/.test(config.tenant) && tenantId !== config.tenant) {
    throw new SignInRefused('That account belongs to a different organization than the one this server is set up for.');
  }
  return {
    id,
    tenantId,
    upn: printable(claims.preferred_username ?? claims.upn ?? claims.email, 256) || id,
    name: printable(claims.name, 256),
  };
}

const SETUP_HINTS: Record<string, string> = {
  AADSTS7000215: 'the client secret is wrong (use the secret\'s Value, not its ID)',
  AADSTS7000222: 'the client secret has expired: create a new one on the app registration and update the Worker',
  AADSTS700016: 'the Application (client) ID is not an app registration in this tenant',
  AADSTS50011: 'the redirect URI is not saved on the app registration',
  AADSTS65001: 'the app registration has not been granted the permissions it asks for: an administrator must grant admin consent',
  AADSTS90094: 'the permissions this sign-in asks for need an administrator\'s approval',
  AADSTS50105: 'your account has not been assigned to this application in Microsoft Entra',
  AADSTS53003: 'a Conditional Access policy blocked the sign-in',
};

function setupHint(reply: TokenReply): string {
  const known = entraCodes(reply).map((code) => SETUP_HINTS[code]).filter(Boolean);
  return known.length ? ` Microsoft says ${known.join('; ')}.` : '';
}

/** Turns the code Entra sent to this server's callback into the person's tokens and identity. */
export async function exchangeCode(
  config: Config,
  profile: Profile,
  input: { code: string; redirectUri: string; codeVerifier: string },
): Promise<{ tokens: GraphTokens; user: SignedInUser }> {
  const app = appFor(config, profile);
  const reply = await postToken(config, app, {
    grant_type: 'authorization_code',
    code: input.code,
    redirect_uri: input.redirectUri,
    code_verifier: input.codeVerifier,
  });
  if (!reply.ok) {
    if (isTemporary(reply)) throw new UpstreamError(`Microsoft could not finish the sign-in (${refusal(reply)}). Try again in a minute.`);
    const names = profile === 'admin' ? 'MS365_ADMIN_CLIENT_ID and MS365_ADMIN_CLIENT_SECRET' : 'MS365_CLIENT_ID and MS365_CLIENT_SECRET';
    throw new SignInRefused(
      `Microsoft refused to finish the sign-in (${refusal(reply)}).${setupHint(reply)} Whoever runs this server should check ${names}, ` +
        `and that the Entra app registration has the Web redirect URI "${input.redirectUri}".`,
    );
  }
  if (typeof reply.payload.refresh_token !== 'string' || !reply.payload.refresh_token) {
    // Without one the sign-in would silently end within the hour.
    throw new SignInRefused('Microsoft signed you in but gave this server no way to stay signed in (no refresh token was issued).');
  }
  const user = readIdToken(config, app, reply.payload.id_token);
  return { tokens: tokensFrom(reply.payload, reply.payload.refresh_token, []), user };
}

/**
 * Swaps a refresh token for a new access token. Entra usually hands back a new refresh token as
 * well; if it does not, the current one stays. Throws SignInRefused when the sign-in is over for
 * good, UpstreamError when it is worth trying again.
 *
 * Ending a sign-in cannot be undone, so only Entra saying the grant itself is no longer good
 * (the account was disabled or deleted, its sessions were revoked, its password changed, or a
 * Conditional Access policy now wants a fresh sign-in) ends it. Every other refusal, such as an
 * expired client secret, leaves the sign-in in place for when whoever runs the server has fixed it.
 */
export async function refreshTokens(config: Config, profile: Profile, current: GraphTokens, scope: string): Promise<GraphTokens> {
  const reply = await postToken(config, appFor(config, profile), { grant_type: 'refresh_token', refresh_token: current.refreshToken, scope });
  if (reply.ok) {
    const rotated = typeof reply.payload.refresh_token === 'string' && reply.payload.refresh_token ? reply.payload.refresh_token : current.refreshToken;
    return tokensFrom(reply.payload, rotated, current.scopes);
  }
  const code = errorCode(reply);
  if (code === 'invalid_grant' || code === 'interaction_required') {
    throw new SignInRefused(`Microsoft would not renew this sign-in (${refusal(reply)}). Sign in again.`);
  }
  if (isTemporary(reply) || (reply.status >= 200 && reply.status < 300)) {
    throw new UpstreamError(`Microsoft could not renew the sign-in (${refusal(reply)}). Try again in a minute.`);
  }
  // Not about this person, and not likely to pass on its own: say so where whoever runs the server will see it.
  console.error(JSON.stringify({ event: 'entra_refresh_refused', profile, status: reply.status, ...(code ? { code } : {}), entra: entraCodes(reply) }));
  throw new UpstreamError(
    `Microsoft would not renew the sign-in (${refusal(reply)}).${setupHint(reply)} Whoever runs this server should check its Entra app registration. ` +
      `If this keeps happening, disconnect and reconnect this server in the MCP client to sign in again.`,
  );
}
