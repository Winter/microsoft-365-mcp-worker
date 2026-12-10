/**
 * Sign-in. An MCP client sends the person's browser to /authorize, which shows what is asking
 * and lets them tick what the connection may do. Approving sends the browser on to Microsoft,
 * where they sign in with their own work account. Microsoft sends it back to /callback, and the
 * tokens issued there are kept with the sign-in, so every call runs as that person.
 *
 * Which endpoint a sign-in is for comes from the "resource" the client asked a token for
 * (RFC 8707), which the OAuth library validates and stores. The administrator endpoint signs in
 * through its own Entra app registration and, unless switched off, refuses accounts that hold no
 * Microsoft Entra administrator role.
 */
import { AuthorizationError, authorizationErrorRedirect, CimdFetchError, type AuthRequest, type OAuthHelpers } from '@cloudflare/workers-oauth-provider';
import { profilesOf, type Config, type Env } from './config.ts';
import { appFor, authorizeUrl, exchangeCode, scopesFor, SignInRefused, type GraphTokens, type SignedInUser } from './entra.ts';
import { Graph, GraphError, UpstreamError } from './graph.ts';
import { consentPage, messagePage, type ConsentNotice } from './pages.ts';
import { pkcePair } from './security.ts';
import { PROFILE_INFO, type Profile } from './types.ts';

/** What a sign-in stores with its tokens, encrypted by the OAuth library. Only this file creates it. */
export interface SignInProps {
  via: 'entra';
  profile: Profile;
  /** The Entra app registration the tokens belong to: a sign-in ends when the server is pointed at another. */
  app: string;
  client: string;
  user: SignedInUser;
  /** The scopes asked of Entra at sign-in, asked for again at every renewal. */
  entraScope: string;
  graph: GraphTokens;
}

/** Kept by the OAuth library while the browser is away at Microsoft. Never sent there. */
interface PendingSignIn {
  verifier: string;
  entraScope: string;
  profile: Profile;
}

/** A sign-in step that cannot go on. Shown on a page of this server's own; the message is safe to show. */
class SignInProblem extends Error {}

const NOTICES: readonly ConsentNotice[] = ['no_access'];
const MAX_RETURN_QUERY = 8192;

/** Names the Entra app registration an endpoint signs people in with. */
export function appId(config: Config, profile: Profile): string {
  return `${config.loginUrl}|${config.tenant}|${appFor(config, profile).clientId}`;
}

/** This server's callback address, which must be saved on each Entra app registration as a Web redirect URI. */
export function callbackUrl(origin: string): string {
  return `${origin}/callback`;
}

/** The canonical address of an endpoint, which is also the audience of the tokens issued for it. */
export function resourceUrl(origin: string, profile: Profile): string {
  return `${origin}${PROFILE_INFO[profile].path}`;
}

/** Which endpoint an authorization request is for. The library has already checked the resource is one of ours. */
function profileOf(config: Config, origin: string, request: AuthRequest): Profile {
  const profile = profilesOf(config).find((candidate) => resourceUrl(origin, candidate) === request.resource);
  if (!profile) throw new SignInProblem('This sign-in is for an address this server does not serve');
  return profile;
}

/**
 * Best-effort throttle for the endpoints that need no credentials. Cloudflare
 * counts per location, so treat it as a brake, not a guarantee.
 */
export async function isRateLimited(env: Env, bucket: string, request: Request): Promise<boolean> {
  if (!env.RATE_LIMITER) return false;
  const ip = request.headers.get('CF-Connecting-IP') ?? 'unknown';
  const { success } = await env.RATE_LIMITER.limit({ key: `${bucket}:${ip}` });
  return !success;
}

function logSignIn(record: Record<string, unknown>): void {
  console.log(JSON.stringify({ event: 'sign_in', ...record }));
}

function tooMany(): Response {
  const response = messagePage('Too many attempts', 'Wait a minute, then start connecting again from your MCP client.', 429);
  response.headers.set('Retry-After', '60');
  return response;
}

/** Sends the browser back to a fresh copy of the sign-in page. Only ever points at this server's own /authorize. */
function retry(request: Request, returnQuery: string, notice: ConsentNotice): Response {
  const target = new URL('/authorize', request.url);
  target.search = returnQuery.slice(0, MAX_RETURN_QUERY);
  target.searchParams.set('notice', notice);
  return new Response(null, { status: 303, headers: { Location: target.pathname + target.search, 'Cache-Control': 'no-store' } });
}

async function showConsent(request: Request, env: Env, config: Config, oauth: OAuthHelpers): Promise<Response> {
  if (await isRateLimited(env, 'consent-view', request)) return tooMany();

  // "notice" is ours, not part of the OAuth request: take it off before the library sees the URL.
  const url = new URL(request.url);
  const raw = url.searchParams.get('notice');
  const notice = NOTICES.find((candidate) => candidate === raw);
  url.searchParams.delete('notice');

  const authRequest = await oauth.parseAuthRequest(new Request(url, request));
  const profile = profileOf(config, url.origin, authRequest);
  const details = await oauth.describeConsent(authRequest); // before beginConsent: a failed lookup leaves nothing stored
  const consent = await oauth.beginConsent(authRequest);
  return consentPage({ details, profile, handle: consent.handle, returnQuery: url.search.replace(/^\?/, ''), config, notice, headers: consent.headers });
}

async function submitConsent(request: Request, env: Env, config: Config, oauth: OAuthHelpers): Promise<Response> {
  if (await isRateLimited(env, 'consent-submit', request)) return tooMany();

  const form = await request.formData();
  const field = (name: string): string => {
    const value = form.get(name);
    return typeof value === 'string' ? value : '';
  };
  const handle = field('handle');

  if (field('decision') !== 'approve') {
    const denied = await oauth.denyConsent(request, handle);
    logSignIn({ outcome: 'cancelled', client: denied.request.clientId });
    return new Response(null, { status: 302, headers: denied.headers });
  }

  // The form says which endpoint it was shown for; that is only believed once the stored request agrees, below.
  const claimed = profilesOf(config).find((candidate) => candidate === field('profile'));
  if (!claimed) throw new SignInProblem('The sign-in form was incomplete');
  // The person can grant less than the manifest allows, never more.
  const ticked = form.getAll('feature');
  const features = config.permissions.features[claimed].filter((feature) => ticked.includes(feature));
  if (!features.length) return retry(request, field('return'), 'no_access');

  // Only now, with this client approved in this browser, does anything go to Microsoft.
  const approved = await oauth.approveConsent(request, handle, { scope: features });
  const origin = new URL(request.url).origin;
  const profile = profileOf(config, origin, approved.request);
  if (profile !== claimed) throw new SignInProblem('The sign-in form does not match the request it was shown for');

  const { verifier, challenge } = await pkcePair();
  const pending: PendingSignIn = { verifier, entraScope: scopesFor(config, profile, features), profile };
  const upstream = await oauth.beginUpstream(approved.request, { data: pending, headers: approved.headers });
  upstream.headers.set(
    'Location',
    authorizeUrl(config, appFor(config, profile), { redirectUri: callbackUrl(origin), scope: pending.entraScope, state: upstream.state, codeChallenge: challenge }),
  );
  return new Response(null, { status: 302, headers: upstream.headers });
}

/**
 * Whether the account holds any Microsoft Entra administrator role right now, directly or
 * through a group. Throws when Graph will not say, and the caller then refuses the sign-in.
 */
export async function holdsDirectoryRole(config: Config, tokens: GraphTokens, user: SignedInUser): Promise<boolean> {
  const graph = new Graph(config, { profile: 'admin', accessToken: tokens.accessToken, scopes: tokens.scopes, user });
  const page = await graph.list({
    path: '/me/transitiveMemberOf/microsoft.graph.directoryRole',
    query: { $select: 'id', $count: 'true' },
    headers: { ConsistencyLevel: 'eventual' },
  });
  return page.value.length > 0;
}

const ENTRA_ERROR = /^[a-z_]{1,40}$/;

async function finishSignIn(request: Request, env: Env, config: Config, oauth: OAuthHelpers): Promise<Response> {
  if (await isRateLimited(env, 'callback', request)) return tooMany();

  // The request the person approved, recovered from storage: refused unless this is the browser that approved it, and only once.
  const resumed = await oauth.finishUpstream<PendingSignIn>(request);
  const url = new URL(request.url);
  const profile = profileOf(config, url.origin, resumed.request);
  if (resumed.data?.profile !== profile) throw new SignInProblem('The sign-in does not match the request it was started for');
  const base = { endpoint: profile, client: resumed.request.clientId };

  const code = url.searchParams.get('code');
  if (url.searchParams.has('error') || !code) {
    const reason = url.searchParams.get('error') ?? '';
    logSignIn({ ...base, outcome: 'refused_at_microsoft', ...(ENTRA_ERROR.test(reason) ? { reason } : {}) });
    resumed.headers.set('Location', authorizationErrorRedirect(resumed.request, 'access_denied', 'The Microsoft sign-in was cancelled or refused.'));
    return new Response(null, { status: 302, headers: resumed.headers });
  }

  let tokens: GraphTokens;
  let user: SignedInUser;
  try {
    ({ tokens, user } = await exchangeCode(config, profile, { code, redirectUri: callbackUrl(url.origin), codeVerifier: resumed.data.verifier }));
  } catch (error) {
    if (!(error instanceof UpstreamError)) throw error;
    // Shown here, where the person who can act on it is looking, rather than passed to the client as a bare error code.
    logSignIn({ ...base, outcome: error instanceof SignInRefused ? 'refused_by_microsoft' : 'microsoft_unavailable' });
    return messagePage('The Microsoft sign-in did not finish', `${error.message} Then start connecting again from your MCP client.`, 502, resumed.headers);
  }

  if (profile === 'admin' && config.adminRequiresRole) {
    let allowed: boolean;
    try {
      allowed = await holdsDirectoryRole(config, tokens, user);
    } catch (error) {
      if (!(error instanceof GraphError) && !(error instanceof UpstreamError)) throw error;
      // Not knowing is treated as no.
      logSignIn({ ...base, outcome: 'role_check_failed', user: user.upn, ...(error instanceof GraphError ? { status: error.status, code: error.code } : {}) });
      return messagePage(
        'Could not confirm your administrator role',
        'Microsoft Graph would not say which administrator roles your account holds, so the administrator connection was not opened. ' +
          'Whoever runs this server should check that the admin app registration has been granted its permissions, then try again.',
        403,
        resumed.headers,
      );
    }
    if (!allowed) {
      logSignIn({ ...base, outcome: 'not_an_administrator', user: user.upn });
      return messagePage(
        'This connection is for administrators',
        `${user.upn} holds no Microsoft Entra administrator role right now, so the administrator connection was not opened. ` +
          'If your role is activated on demand (Privileged Identity Management), activate it and connect again. For your own mail, calendar and files, use the Microsoft 365 connection instead.',
        403,
        resumed.headers,
      );
    }
  }

  let client = resumed.request.clientId;
  try {
    const name = (await oauth.lookupClient(resumed.request.clientId))?.clientName;
    if (name) client = name.replace(/[^\x20-\x7e]/g, '?').slice(0, 80);
  } catch (error) {
    if (!(error instanceof CimdFetchError)) throw error;
  }

  // Checked when the form was approved; checked again in case the manifest changed while the browser was at Microsoft.
  const features = config.permissions.features[profile].filter((feature) => resumed.request.scope.includes(feature));
  const props: SignInProps = { via: 'entra', profile, app: appId(config, profile), client, user, entraScope: resumed.data.entraScope, graph: tokens };
  const { redirectTo } = await oauth.completeAuthorization({
    request: resumed.request, // from the library's storage, not from the callback's address
    userId: `${profile}-${user.id}`,
    metadata: { endpoint: profile, client, user: user.upn, features },
    scope: features,
    props,
  });
  logSignIn({ ...base, outcome: 'approved', client, clientId: resumed.request.clientId, user: user.upn, userId: user.id, features, graphScopes: tokens.scopes });
  resumed.headers.set('Location', redirectTo);
  return new Response(null, { status: 302, headers: resumed.headers });
}

/** Runs one step of the sign-in and shows its expected failures on a page of this server's own. */
async function guarded(step: () => Promise<Response>): Promise<Response> {
  try {
    return await step();
  } catch (error) {
    // A refused request is shown here, never bounced to the client's redirect address: anyone can
    // register a client, and this server should not become a link that forwards to their site.
    if (error instanceof AuthorizationError || error instanceof SignInProblem) {
      const reason = error instanceof AuthorizationError ? error.description : error.message;
      return messagePage('This sign-in link cannot be used', `${reason.replace(/\.$/, '')}. Start connecting again from your MCP client.`, 400);
    }
    if (error instanceof CimdFetchError) {
      console.warn(JSON.stringify({ event: 'client_metadata_failed', detail: error.detail }));
      return messagePage('This app could not be verified', 'Its published details could not be read. Try again, or use a different MCP client.', 400);
    }
    throw error;
  }
}

export function handleAuthorize(request: Request, env: Env, config: Config, oauth: OAuthHelpers): Promise<Response> {
  return guarded(async () => {
    if (request.method === 'GET') return showConsent(request, env, config, oauth);
    if (request.method === 'POST') return submitConsent(request, env, config, oauth);
    return new Response(null, { status: 405, headers: { Allow: 'GET, POST' } });
  });
}

/** Where Microsoft sends the browser once the person has signed in there. */
export function handleCallback(request: Request, env: Env, config: Config, oauth: OAuthHelpers): Promise<Response> {
  return guarded(async () => {
    if (request.method !== 'GET') return new Response(null, { status: 405, headers: { Allow: 'GET' } });
    return finishSignIn(request, env, config, oauth);
  });
}
