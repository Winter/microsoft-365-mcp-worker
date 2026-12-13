/**
 * Worker entry point. One Worker, one OAuth authorization server, two protected MCP endpoints:
 *
 *   /mcp               Microsoft 365: the signed-in person's own mail, calendar, files and Teams
 *   /admin/mcp         Microsoft 365 Admin: tenant administration (only when its own Entra app is configured)
 *   /authorize         the sign-in page an MCP client opens in the person's browser
 *   /callback          where Microsoft sends the browser back once the person has signed in there
 *   /oauth/*, /.well-known/*   OAuth plumbing, served by @cloudflare/workers-oauth-provider
 *   /                  a page that says where to point an MCP client
 *
 * A token is issued for exactly one endpoint (its audience) and is refused at the other.
 */
import {
  OAuthAuthorizationServer,
  OAuthError,
  OAuthResourceServer,
  type OAuthAuthorizationServerOptions,
  type OAuthHelpers,
  type OAuthResourceContext,
} from '@cloudflare/workers-oauth-provider';
import { appId, callbackUrl, handleAuthorize, handleCallback, isRateLimited, resourceUrl, type SignInProps } from './auth.ts';
import { TOOLS } from './catalog/index.ts';
import { getConfig, profilesOf, type Config, type Env } from './config.ts';
import { refreshTokens, resourceTokenSource, SignInRefused } from './entra.ts';
import { UpstreamError } from './graph.ts';
import { handleMcp, type Grant } from './mcp.ts';
import { landingPage, messagePage, misconfiguredResponse } from './pages.ts';
import { featureOf, PROFILE_INFO, type Profile } from './types.ts';

/** Whatever a token's sign-in stored. Anything but SignInProps is not from this version of the server and is refused. */
type Props = SignInProps | { via?: undefined } | undefined;

/**
 * A person's Graph token is renewed once it has less than this left. Entra's access tokens last
 * an hour or a little more. A client that renews early is handed a token ending when the Graph
 * one does, so the threshold has to be well above any client's notice, or that client would
 * come straight back for another.
 */
const RENEW_WITHIN_MS = 30 * 60_000;
/** A token of this server's stops working this long before the Graph token it stands for. */
const EXPIRY_MARGIN_SECONDS = 60;
const ACCESS_TOKEN_TTL_SECONDS = 60 * 60;
/** A connection nobody has used for this long has to sign in again. Each use starts the clock afresh. */
const IDLE_SIGN_IN_SECONDS = 30 * 24 * 60 * 60;

/** Every feature any tool uses. The consent page offers the part of it the manifest enables. */
const ALL_FEATURES = [...new Set(TOOLS.map(featureOf))];

function unauthorized(resource: string, description: string): Response {
  const metadata = new URL(resource);
  metadata.pathname = `/.well-known/oauth-protected-resource${metadata.pathname}`;
  return Response.json(
    { error: 'invalid_token', error_description: description },
    {
      status: 401,
      headers: {
        'WWW-Authenticate': `Bearer realm="OAuth", error="invalid_token", error_description="${description}", resource_metadata="${metadata.href}"`,
        'Cache-Control': 'no-store',
      },
    },
  );
}

/** One OAuth setup per address this Worker is reached at; the address is not known before the first deploy. */
interface Site {
  fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response>;
}

function buildSite(origin: string, config: Config): Site {
  const profiles = profilesOf(config);
  const profileOfResource = (resource: string): Profile | undefined => profiles.find((profile) => resourceUrl(origin, profile) === resource);

  const options: OAuthAuthorizationServerOptions<Env> = {
    issuer: origin,
    resources: profiles.map((profile) => resourceUrl(origin, profile)),
    defaultResource: resourceUrl(origin, 'user'),
    clientRegistrationEndpoint: '/oauth/register',
    scopesSupported: ALL_FEATURES,
    clientIdMetadataDocumentEnabled: true,
    accessTokenTTL: ACCESS_TOKEN_TTL_SECONDS,
    refreshTokenTTL: IDLE_SIGN_IN_SECONDS,
    refreshTokenIdleTTL: IDLE_SIGN_IN_SECONDS,

    // Runs when a sign-in is turned into tokens and at every refresh. Each token this server issues carries the
    // person's current Graph token and ends before it does, so the client comes back here in time to renew both.
    async tokenExchangeCallback({ props, resource }) {
      const stored = props as Props;
      if (stored?.via !== 'entra') throw new OAuthError('invalid_grant', { description: 'This sign-in is not from this version of the server. Sign in again.' });
      const profile = profileOfResource(resource);
      if (!profile || stored.profile !== profile) throw new OAuthError('invalid_grant', { description: 'This sign-in is for a different endpoint. Sign in again.' });
      if (stored.app !== appId(config, profile)) {
        throw new OAuthError('invalid_grant', { description: 'The server signs in with a different Microsoft Entra application now. Sign in again.' });
      }
      let graph = stored.graph;
      if (graph.expiresAt - Date.now() < RENEW_WITHIN_MS) {
        try {
          graph = await refreshTokens(config, profile, graph, stored.entraScope);
        } catch (error) {
          // Entra ended the sign-in (the account was disabled, its sessions revoked, its password changed): invalid_grant also ends it here.
          if (error instanceof SignInRefused) throw new OAuthError('invalid_grant', { description: error.message });
          // Anything else may pass, or is for whoever runs the server to fix: leave the sign-in alone so the client can try again.
          if (error instanceof UpstreamError) throw new OAuthError('temporarily_unavailable', { description: error.message, statusCode: 503 });
          throw error;
        }
      }
      const remaining = Math.floor((graph.expiresAt - Date.now()) / 1000) - EXPIRY_MARGIN_SECONDS;
      return {
        // Kept with the sign-in, so a refresh token Entra replaced is not lost.
        newProps: { ...stored, graph } satisfies SignInProps,
        accessTokenTTL: Math.min(ACCESS_TOKEN_TTL_SECONDS, Math.max(60, remaining)),
      };
    },

    onError({ code, status, internal }) {
      if (status >= 500) console.error(JSON.stringify({ event: 'oauth_error', code, status, category: internal.category, reason: internal.reason }));
    },
  };
  const authorizationServer = new OAuthAuthorizationServer<Env>(options);

  let cached: { env: Env; helpers: OAuthHelpers } | undefined;
  const helpers = (env: Env): OAuthHelpers => {
    if (cached?.env !== env) cached = { env, helpers: authorizationServer.getOAuthApi(env) };
    return cached.helpers;
  };

  async function serveMcp(profile: Profile, request: Request, env: Env, ctx: OAuthResourceContext<Props>): Promise<Response> {
    const resource = resourceUrl(origin, profile);
    if (new URL(request.url).pathname !== PROFILE_INFO[profile].path) return new Response(null, { status: 404 });
    const props = ctx.props;
    const auth = ctx.auth;

    // The library has checked the token was issued for this endpoint. What the sign-in stored must agree.
    if (props?.via !== 'entra' || props.profile !== profile || auth.audience !== resource) return unauthorized(resource, 'Token not recognised. Sign in again.');
    if (props.app !== appId(config, profile)) {
      // The server now signs in with a different Entra application: this sign-in can never be renewed, so end it.
      const [userId, grantId] = auth.token.split(':');
      if (userId && grantId) ctx.waitUntil(helpers(env).revokeGrant(grantId, userId).catch(() => undefined));
      return unauthorized(resource, 'The server signs in with a different Microsoft Entra application now. Sign in again.');
    }
    // Cannot normally happen, because this server's token ends first. Answering 401 makes the client renew.
    if (props.graph.expiresAt <= Date.now()) return unauthorized(resource, 'The Microsoft sign-in needs renewing.');

    const grant: Grant = {
      profile,
      // What was ticked at sign-in, less anything the manifest has stopped offering since.
      features: config.permissions.features[profile].filter((feature) => auth.scope.includes(feature)),
      client: props.client,
      session: {
        profile,
        accessToken: props.graph.accessToken,
        scopes: props.graph.scopes,
        user: { id: props.user.id, upn: props.user.upn, name: props.user.name },
        // SharePoint's own API takes its own token, got from the same sign-in when a tool needs one.
        resourceToken: resourceTokenSource(config, profile, props.graph.refreshToken),
      },
    };
    return handleMcp(request, config, grant);
  }

  const resourceServers = new Map(
    profiles.map((profile) => [
      profile,
      new OAuthResourceServer<Env, Props>({
        resourceMetadata: { resource: resourceUrl(origin, profile), authorization_servers: [origin], resource_name: `${PROFILE_INFO[profile].title} MCP server` },
        validateToken: (env) => (resource, token) => authorizationServer.validateToken<Props>(resource, token, env),
        handler: { fetch: (request, env, ctx) => serveMcp(profile, request, env, ctx) },
      }),
    ]),
  );

  /** The endpoint a path belongs to: the endpoint itself, anything under it, or its resource metadata document. */
  function endpointFor(pathname: string): Profile | undefined {
    // Longest path first, so "/admin/mcp" is never taken for something under "/mcp".
    for (const profile of [...profiles].sort((a, b) => PROFILE_INFO[b].path.length - PROFILE_INFO[a].path.length)) {
      const path = PROFILE_INFO[profile].path;
      for (const prefix of ['', '/.well-known/oauth-protected-resource']) {
        if (pathname === `${prefix}${path}` || pathname.startsWith(`${prefix}${path}/`)) return profile;
      }
    }
    return undefined;
  }

  return {
    async fetch(request, env, ctx) {
      const url = new URL(request.url);
      const endpoint = endpointFor(url.pathname);
      if (endpoint) return resourceServers.get(endpoint)!.fetch(request, env, ctx);
      if (url.pathname === '/authorize') return handleAuthorize(request, env, config, helpers(env));
      if (url.pathname === '/callback') return handleCallback(request, env, config, helpers(env));
      if (url.pathname === '/' && (request.method === 'GET' || request.method === 'HEAD')) return landingPage(origin, profiles, callbackUrl(origin));
      if (url.pathname.startsWith('/oauth/') || url.pathname.startsWith('/.well-known/')) return authorizationServer.fetch(request, env, ctx);
      return messagePage('Not found', 'There is nothing at this address.', 404);
    },
  };
}

const sites = new Map<string, { config: Config; site: Site }>();
const LOOPBACK = new Set(['localhost', '127.0.0.1', '[::1]']);

export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const result = getConfig(env);
    if (!result.ok) {
      console.error(JSON.stringify({ event: 'misconfigured', problems: result.problems }));
      return misconfiguredResponse(request, result.problems);
    }

    const url = new URL(request.url);
    if (url.protocol !== 'https:' && !LOOPBACK.has(url.hostname)) {
      return messagePage('HTTPS is required', 'Use the https:// address of this server.', 400);
    }
    if (url.pathname === '/oauth/register' && request.method === 'POST' && (await isRateLimited(env, 'register', request))) {
      return Response.json(
        { error: 'temporarily_unavailable', error_description: 'Too many registrations. Try again in a minute.' },
        { status: 429, headers: { 'Retry-After': '60' } },
      );
    }

    let entry = sites.get(url.origin);
    if (!entry || entry.config !== result.config) {
      if (sites.size >= 8) sites.clear();
      entry = { config: result.config, site: buildSite(url.origin, result.config) };
      sites.set(url.origin, entry);
    }
    return entry.site.fetch(request, env, ctx);
  },
} satisfies ExportedHandler<Env>;
