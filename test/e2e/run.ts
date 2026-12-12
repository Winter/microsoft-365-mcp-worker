/**
 * End-to-end check: runs the real Worker in `wrangler dev` against a stand-in Microsoft (Entra ID
 * and Graph) and drives it with the official MCP client, signing in the way a person does: the
 * consent page, Microsoft's own sign-in, and back. Covers both endpoints and the wall between them.
 *
 *   npm run test:e2e
 */
import { execFile, spawn, spawnSync, type ChildProcess } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { Client, StreamableHTTPClientTransport, type OAuthClientProvider } from '@modelcontextprotocol/client';
import { ACCOUNTS, ADMIN_APP, LIBRARY, REPLACEMENT_APP, SECRETS, startMockMicrosoft, TENANT, USER_APP, type MockMicrosoft } from './mock-microsoft.ts';
import { quickXorHash } from './quickxorhash.ts';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const PORT = 8792;
const ORIGIN = `http://localhost:${PORT}`;
const CALLBACK = `${ORIGIN}/callback`;
const REDIRECT = 'http://127.0.0.1:9/callback';
const WINDOWS = process.platform === 'win32';

let passed = 0;
const failures: string[] = [];
function check(name: string, condition: unknown, detail?: unknown): void {
  if (condition) {
    passed++;
    console.log(`  ok   ${name}`);
  } else {
    failures.push(name);
    console.log(`  FAIL ${name}${detail === undefined ? '' : `\n       ${typeof detail === 'string' ? detail : JSON.stringify(detail)}`}`);
  }
}

async function startWorker(microsoftUrl: string, state: string, extra: Record<string, string> = {}): Promise<ChildProcess> {
  const vars: Record<string, string> = {
    MS365_TENANT_ID: TENANT,
    MS365_CLIENT_ID: USER_APP,
    MS365_CLIENT_SECRET: SECRETS[USER_APP]!,
    MS365_ADMIN_CLIENT_ID: ADMIN_APP,
    MS365_ADMIN_CLIENT_SECRET: SECRETS[ADMIN_APP]!,
    MS365_ALLOW_CUSTOM_HOSTS: 'true',
    MS365_LOGIN_URL: microsoftUrl,
    MS365_GRAPH_URL: microsoftUrl,
    MAX_RESPONSE_CHARS: '20000',
    ...extra,
  };
  // An empty value means "leave this one out".
  for (const name of Object.keys(vars)) if (vars[name] === '') delete vars[name];
  // Wrangler's own script, run with this Node: `npx` is a .cmd file on Windows, which spawn cannot start.
  const args = [join(root, 'node_modules/wrangler/bin/wrangler.js'), 'dev', '--port', String(PORT), '--ip', '127.0.0.1', '--persist-to', state, '--show-interactive-dev-session=false'];
  for (const [name, value] of Object.entries(vars)) args.push('--var', `${name}:${value}`);
  const child = spawn(process.execPath, args, { cwd: root, env: { ...process.env, WRANGLER_SEND_METRICS: 'false', CI: '1' }, stdio: ['ignore', 'pipe', 'pipe'], detached: !WINDOWS });
  let output = '';
  child.stdout!.on('data', (chunk) => (output += chunk));
  child.stderr!.on('data', (chunk) => (output += chunk));
  const deadline = Date.now() + 90_000;
  while (Date.now() < deadline) {
    if (child.exitCode !== null) throw new Error(`wrangler dev exited early:\n${output}`);
    try {
      const response = await fetch(`${ORIGIN}/`);
      if (response.status === 200 || response.status === 503) {
        if (response.status === 503) throw new Error(`worker reports misconfiguration: ${await response.text()}`);
        return child;
      }
    } catch (error) {
      if (error instanceof Error && error.message.startsWith('worker reports')) {
        await stopWorker(child).catch(() => undefined);
        throw error;
      }
    }
    await new Promise((done) => setTimeout(done, 500));
  }
  await stopWorker(child).catch(() => undefined);
  throw new Error(`wrangler dev did not start in time:\n${output}`);
}

async function stopWorker(child: ChildProcess): Promise<void> {
  // wrangler starts workerd, so stop the whole process tree: a process group, or taskkill on Windows.
  const signal = (name: NodeJS.Signals) => {
    try {
      if (WINDOWS) spawnSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
      else process.kill(-child.pid!, name);
    } catch {
      // already gone
    }
  };
  if (child.exitCode === null) {
    const exited = new Promise((done) => child.once('exit', done));
    signal('SIGTERM');
    await Promise.race([exited, new Promise((done) => setTimeout(done, 5000))]);
  }
  signal('SIGKILL');
  // Wait until the port is really free before anything else starts on it.
  for (let attempt = 0; attempt < 40; attempt++) {
    try {
      await fetch(`${ORIGIN}/`);
    } catch {
      return;
    }
    await new Promise((done) => setTimeout(done, 250));
  }
  throw new Error('the previous Worker is still answering');
}

type Endpoint = 'user' | 'admin';
const PATHS: Record<Endpoint, string> = { user: '/mcp', admin: '/admin/mcp' };
const PREFIX: Record<Endpoint, string> = { user: 'm365', admin: 'm365_admin' };

/** Runs a tool the way an assistant does in the default (compact) mode. */
function run(client: Client, name: string, args: Record<string, unknown>, endpoint: Endpoint = 'user') {
  return client.callTool({ name: `${PREFIX[endpoint]}_call_tool`, arguments: { name, arguments: args } });
}

function textOf(result: unknown): string {
  const content = (result as { content?: { type: string; text?: string }[] }).content ?? [];
  return content.map((part) => part.text ?? '').join('\n');
}

let visitors = 0;

/**
 * Just enough of a browser: keeps each site's cookies to itself, never follows
 * redirects on its own. Each one is a different visitor, with its own address,
 * which is what the Worker's rate limiter counts by. (Cloudflare sets that
 * header itself in production; only a local Worker takes it from the caller.)
 */
class Browser {
  private cookies = new Map<string, Map<string, string>>();
  private address = `10.0.0.${++visitors}`;
  async request(url: string, init: RequestInit = {}): Promise<Response> {
    const host = new URL(url).host;
    const jar = this.cookies.get(host) ?? new Map<string, string>();
    this.cookies.set(host, jar);
    const headers = new Headers(init.headers);
    if (jar.size) headers.set('Cookie', [...jar].map(([name, value]) => `${name}=${value}`).join('; '));
    headers.set('Accept', 'text/html');
    headers.set('CF-Connecting-IP', this.address);
    const response = await fetch(url, { ...init, headers, redirect: 'manual' });
    for (const cookie of response.headers.getSetCookie()) {
      const [pair] = cookie.split(';');
      const index = pair!.indexOf('=');
      const name = pair!.slice(0, index);
      const value = pair!.slice(index + 1);
      if (/max-age=0/i.test(cookie) || value === '') jar.delete(name);
      else jar.set(name, value);
    }
    return response;
  }
}

function hidden(html: string, name: string): string {
  const match = html.match(new RegExp(`name="${name}" value="([^"]*)"`));
  if (!match) throw new Error(`no hidden field "${name}" in page`);
  return match[1]!.replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)));
}

const form = (fields: Record<string, string>) => ({ method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(fields).toString() });

interface StoredTokens {
  access_token: string;
  refresh_token?: string;
  expires_in?: number;
}

class MemoryOAuthProvider implements OAuthClientProvider {
  authorizationUrl?: URL;
  private info?: unknown;
  private stored?: unknown;
  private verifier = '';
  private discovery?: unknown;
  private name: string;
  constructor(name: string) {
    this.name = name;
  }
  get redirectUrl(): string {
    return REDIRECT;
  }
  get clientMetadata() {
    return {
      client_name: this.name,
      redirect_uris: [REDIRECT],
      grant_types: ['authorization_code', 'refresh_token'],
      response_types: ['code'],
      token_endpoint_auth_method: 'none',
    };
  }
  clientInformation() {
    return this.info as never;
  }
  get clientId(): string {
    return (this.info as { client_id: string }).client_id;
  }
  saveClientInformation(info: unknown) {
    this.info = info;
  }
  tokens() {
    return this.stored as never;
  }
  saveTokens(tokens: unknown) {
    this.stored = tokens;
  }
  currentTokens(): StoredTokens {
    return this.stored as StoredTokens;
  }
  redirectToAuthorization(url: URL) {
    this.authorizationUrl = url;
  }
  saveCodeVerifier(verifier: string) {
    this.verifier = verifier;
  }
  codeVerifier() {
    return this.verifier;
  }
  // Kept so the client checks that the code came back from the server it started with.
  saveDiscoveryState(state: unknown) {
    this.discovery = state;
  }
  discoveryState() {
    return this.discovery as never;
  }
}

/** An MCP client's first contact: it is refused, and told where to send the person's browser. */
async function startConnecting(name: string, endpoint: Endpoint = 'user'): Promise<{ provider: MemoryOAuthProvider; transport: StreamableHTTPClientTransport; refused: boolean }> {
  const provider = new MemoryOAuthProvider(name);
  const transport = new StreamableHTTPClientTransport(new URL(`${ORIGIN}${PATHS[endpoint]}`), { authProvider: provider });
  let refused = false;
  try {
    await new Client({ name: 'e2e', version: '1.0.0' }).connect(transport);
  } catch {
    refused = true;
  }
  return { provider, transport, refused };
}

function consentForm(html: string, features: string[]): RequestInit {
  const body = new URLSearchParams({ handle: hidden(html, 'handle'), return: hidden(html, 'return'), profile: hidden(html, 'profile'), decision: 'approve' });
  for (const feature of features) body.append('feature', feature);
  return { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: body.toString() };
}

/** Opens the consent page and approves it with these features ticked, which sends the browser on to Microsoft. Returns where it was sent. */
async function approve(browser: Browser, provider: MemoryOAuthProvider, features: string[]): Promise<string> {
  const html = await (await browser.request(provider.authorizationUrl!.href)).text();
  const approved = await browser.request(`${ORIGIN}/authorize`, consentForm(html, features));
  return approved.headers.get('location') ?? '';
}

/** The browser's trip to Microsoft and back to this server. Returns the server's final answer. */
async function throughMicrosoft(microsoft: MockMicrosoft, browser: Browser, toMicrosoft: string, account: string | undefined): Promise<Response> {
  microsoft.account = account;
  const backToServer = (await browser.request(toMicrosoft)).headers.get('location') ?? '';
  return browser.request(backToServer);
}

/** Everything a person and their MCP client do to connect: the consent page, Microsoft's sign-in, and back. */
async function signIn(microsoft: MockMicrosoft, account: string, clientName: string, features: string[], endpoint: Endpoint = 'user'): Promise<MemoryOAuthProvider> {
  const { provider, transport } = await startConnecting(clientName, endpoint);
  const browser = new Browser();
  const finished = await throughMicrosoft(microsoft, browser, await approve(browser, provider, features), account);
  const toClient = new URL(finished.headers.get('location') ?? 'http://invalid');
  if (!toClient.searchParams.has('code')) throw new Error(`signing in as ${account} did not finish: HTTP ${finished.status} ${await finished.text()}`);
  await transport.finishAuth(toClient.searchParams);
  return provider;
}

async function connect(provider: MemoryOAuthProvider, endpoint: Endpoint = 'user'): Promise<Client> {
  const client = new Client({ name: 'e2e', version: '1.0.0' });
  await client.connect(new StreamableHTTPClientTransport(new URL(`${ORIGIN}${PATHS[endpoint]}`), { authProvider: provider }));
  return client;
}

/** One MCP request with a given token, without the client library in between. */
function mcp(token: string, endpoint: Endpoint = 'user', method = 'tools/list', params: unknown = {}): Promise<Response> {
  return fetch(`${ORIGIN}${PATHS[endpoint]}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Accept: 'application/json, text/event-stream', ...(token ? { Authorization: `Bearer ${token}` } : {}) },
    body: JSON.stringify({ jsonrpc: '2.0', id: 1, method, params }),
  });
}

/** What an MCP client does when its token is about to expire. Keeps the new tokens, as a client would. */
async function refresh(provider: MemoryOAuthProvider, endpoint: Endpoint = 'user'): Promise<{ status: number; body: Record<string, unknown> }> {
  const response = await fetch(`${ORIGIN}/oauth/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ grant_type: 'refresh_token', refresh_token: provider.currentTokens().refresh_token ?? '', client_id: provider.clientId, resource: `${ORIGIN}${PATHS[endpoint]}` }).toString(),
  });
  const body = (await response.json()) as Record<string, unknown>;
  if (response.ok) provider.saveTokens(body);
  return { status: response.status, body };
}

const formOf = (body: string | undefined) => Object.fromEntries(new URLSearchParams(body ?? ''));
/** The JSON-RPC message in a raw MCP response, whether it came as plain JSON or framed as an event. */
async function rpc(response: Response): Promise<any> {
  const raw = await response.text();
  const data = raw.trimStart().startsWith('{') ? raw : raw.split('\n').filter((line) => line.startsWith('data:')).map((line) => line.slice(5)).join('');
  return JSON.parse(data);
}
const jsonOf = (result: unknown) => JSON.parse(textOf(result).split('\n\n[')[0]!);

async function main(): Promise<void> {
  const microsoft = await startMockMicrosoft({ redirectUris: [CALLBACK] });
  const state = await mkdtemp(join(tmpdir(), 'microsoft-365-mcp-worker-e2e-'));
  let worker = await startWorker(microsoft.url, state);
  const graphCalls = () => microsoft.seen.length;

  try {
    console.log('\nDiscovery and refusal without credentials');
    const landing = await fetch(`${ORIGIN}/`);
    const landingHtml = await landing.text();
    check('landing page names both MCP addresses', landingHtml.includes(`${ORIGIN}/mcp</code>`) && landingHtml.includes(`${ORIGIN}/admin/mcp</code>`));
    check('landing page gives the redirect URI the Entra apps need', landingHtml.includes(`<code>${CALLBACK}</code>`));
    check('landing page forbids scripts and framing', (landing.headers.get('content-security-policy') ?? '').includes("default-src 'none'"));

    for (const endpoint of ['user', 'admin'] as const) {
      const anonymous = await mcp('', endpoint);
      check(`${endpoint}: no token is 401`, anonymous.status === 401, anonymous.status);
      check(`${endpoint}: the challenge points at its own resource metadata`, (anonymous.headers.get('www-authenticate') ?? '').includes(`${ORIGIN}/.well-known/oauth-protected-resource${PATHS[endpoint]}`), anonymous.headers.get('www-authenticate'));
      const madeUp = await mcp('e2e-0123456789abcdef0123456789abcdef-key', endpoint);
      check(`${endpoint}: a token this server did not issue is 401`, madeUp.status === 401, madeUp.status);
      const meta = (await (await fetch(`${ORIGIN}/.well-known/oauth-protected-resource${PATHS[endpoint]}`)).json()) as Record<string, unknown>;
      check(`${endpoint}: resource metadata names the endpoint and this server as its authorization server`, meta.resource === `${ORIGIN}${PATHS[endpoint]}` && JSON.stringify(meta.authorization_servers) === JSON.stringify([ORIGIN]), meta);
    }
    const serverMeta = (await (await fetch(`${ORIGIN}/.well-known/oauth-authorization-server`)).json()) as Record<string, any>;
    check('authorization metadata lists endpoints', serverMeta.authorization_endpoint === `${ORIGIN}/authorize` && serverMeta.token_endpoint === `${ORIGIN}/oauth/token` && serverMeta.registration_endpoint === `${ORIGIN}/oauth/register`, serverMeta);
    check('authorization metadata lists features as scopes', serverMeta.scopes_supported?.includes('mail.read') && serverMeta.scopes_supported?.includes('users.read'), serverMeta.scopes_supported);
    const nowhere = await new Browser().request(`${CALLBACK}?code=anything`);
    check('the callback does nothing for a visit that is not the end of a sign-in', nowhere.status === 400 && !nowhere.headers.get('location'), nowhere.status);
    check('nothing has reached Microsoft yet', graphCalls() === 0 && microsoft.tokenRequests.length === 0 && microsoft.authorizeRequests.length === 0);

    console.log('\nSigning in to the everyday endpoint');
    const first = await startConnecting('E2E <b>Test</b> Client');
    const alice = first.provider;
    check('client is sent to the sign-in page', first.refused && alice.authorizationUrl?.origin === ORIGIN && alice.authorizationUrl.pathname === '/authorize', String(alice.authorizationUrl));
    check('the client asks for a token for the everyday endpoint', alice.authorizationUrl?.searchParams.get('resource') === `${ORIGIN}/mcp`, alice.authorizationUrl?.searchParams.get('resource'));

    const browser = new Browser();
    const page = await browser.request(alice.authorizationUrl!.href);
    const html = await page.text();
    check('sign-in page renders and asks for no key or password', page.status === 200 && html.includes('Continue to Microsoft') && !/type="?password|access key/i.test(html), page.status);
    check('client-supplied name is escaped', !html.includes('<b>Test</b>') && html.includes('&#60;b&#62;Test'), html.match(/<h1>.*<\/h1>/)?.[0]);
    check('page shows where access is sent and warns about local apps', html.includes('<strong>127.0.0.1</strong>') && html.includes('app on your computer'));
    check('reading is ticked to start with', /value="mail\.read" checked/.test(html) && /value="files\.read" checked/.test(html));
    check('writing, sending and deleting are offered but not ticked', /value="mail\.send">/.test(html) && /value="mail\.write">/.test(html) && /value="files\.delete">/.test(html) && !/value="mail\.(send|write|delete)" checked/.test(html));
    check('no administrator feature is offered here', !html.includes('value="users.read"') && !html.includes('administrator connection'));
    check('page cannot be framed or cached', page.headers.get('x-frame-options') === 'DENY' && page.headers.get('cache-control') === 'no-store');

    const stolen = await new Browser().request(`${ORIGIN}/authorize`, consentForm(html, ['mail.read']));
    check('form posted from another browser is rejected', stolen.status === 400 && !stolen.headers.get('location'), stolen.status);

    const greedy = await browser.request(`${ORIGIN}/authorize`, consentForm(html, ['users.read', 'users.execute', 'mail.execute']));
    const greedyLocation = greedy.headers.get('location') ?? '';
    check('ticking only features this endpoint does not offer grants nothing', greedy.status === 303 && greedyLocation.startsWith('/authorize?') && greedyLocation.includes('notice=no_access'), greedyLocation);
    const retryHtml = await (await browser.request(`${ORIGIN}${greedyLocation}`)).text();
    check('retry page says what to fix', retryHtml.includes('Tick at least one box'));
    check('nothing goes to Microsoft before the person approves', microsoft.authorizeRequests.length === 0, microsoft.authorizeRequests);

    const ALICE_FEATURES = ['mail.read', 'mail.send', 'files.read', 'files.write', 'people.read', 'users.read'];
    const approved = await browser.request(`${ORIGIN}/authorize`, consentForm(retryHtml, ALICE_FEATURES));
    const toMicrosoft = approved.headers.get('location') ?? '';
    const asked = formOf(toMicrosoft.split('?')[1]);
    check('approving sends the browser to Microsoft to sign in', approved.status === 302 && toMicrosoft.startsWith(`${microsoft.url}/${TENANT}/oauth2/v2.0/authorize?`), toMicrosoft);
    check('Microsoft is asked through the everyday app registration, and to send the person back here', asked.response_type === 'code' && asked.client_id === USER_APP && asked.redirect_uri === CALLBACK, asked);
    check('the sign-in asks for what the app was pre-approved for, and to stay signed in', asked.scope === 'openid profile offline_access https://graph.microsoft.com/.default', asked.scope);
    check('the sign-in uses PKCE and lets the person pick the account', asked.code_challenge_method === 'S256' && Boolean(asked.code_challenge) && asked.prompt === 'select_account', asked);

    const strangersBrowser = new Browser();
    microsoft.account = 'carol';
    const hijack = await strangersBrowser.request((await strangersBrowser.request(toMicrosoft)).headers.get('location') ?? '');
    check('a Microsoft sign-in finished in another browser is rejected', hijack.status === 400 && !hijack.headers.get('location'), hijack.status);

    const finished = await throughMicrosoft(microsoft, browser, toMicrosoft, 'alice');
    const toClient = new URL(finished.headers.get('location') ?? 'http://invalid');
    check('the person is sent back to the client with a code', finished.status === 302 && toClient.searchParams.has('code') && toClient.origin + toClient.pathname === REDIRECT, finished.headers.get('location'));
    const exchange = formOf(microsoft.tokenRequests.at(-1));
    check('the code was exchanged with the app secret and the PKCE verifier', exchange.grant_type === 'authorization_code' && exchange.client_id === USER_APP && exchange.client_secret === SECRETS[USER_APP] && Boolean(exchange.code_verifier), Object.keys(exchange));
    await first.transport.finishAuth(toClient.searchParams);
    const aliceTokens = alice.currentTokens();
    check('the client holds a token of this server, not a Microsoft one', Boolean(aliceTokens.access_token) && !aliceTokens.access_token.startsWith('graph-') && Boolean(aliceTokens.refresh_token));

    console.log('\nUsing the everyday endpoint');
    const client = await connect(alice);
    const tools = (await client.listTools()).tools;
    check('compact mode lists three tools', tools.length === 3 && tools.map((tool) => tool.name).join() === 'm365_find_tools,m365_describe_tool,m365_call_tool', tools.map((tool) => tool.name));
    check('the call tool says it can change things, since sending was ticked', tools[2]!.annotations?.readOnlyHint === false);
    const overview = textOf(await client.callTool({ name: 'm365_find_tools', arguments: {} }));
    check('the overview says who is signed in and what was granted', overview.includes('Alice Example <alice@contoso.example>') && overview.includes('mail.read, mail.send, files.read, files.write, people.read'), overview.slice(0, 400));
    check('a feature of the other endpoint that was ticked is not granted', !overview.includes('users.read'));
    check('the overview lists features that were left unticked', overview.includes('calendar.read') && overview.includes('not ticked at sign-in'));
    const found = textOf(await client.callTool({ name: 'm365_find_tools', arguments: { query: 'search mail' } }));
    check('search finds the mail search tool', found.includes('mail_search('), found.slice(0, 300));
    const adminSearch = textOf(await client.callTool({ name: 'm365_find_tools', arguments: { query: 'users list directory roles intune' } }));
    check('search never suggests an administrator tool here', !/users_list|roles_list|intune_/.test(adminSearch), adminSearch.slice(0, 300));
    const notTicked = textOf(await client.callTool({ name: 'm365_find_tools', arguments: { query: 'create calendar event' } }));
    check('search explains a tool that was not ticked', notTicked.includes('calendar_create_event') && notTicked.includes('not granted "calendar.write"'), notTicked.slice(0, 500));
    const described = JSON.parse(textOf(await client.callTool({ name: 'm365_describe_tool', arguments: { name: 'mail_search' } })));
    check('describe returns the argument schema', described.arguments?.properties?.query?.type === 'string' && described.access === 'read', described);
    const describedUpload = JSON.parse(textOf(await client.callTool({ name: 'm365_describe_tool', arguments: { name: 'files_upload' } })));
    check('describe warns when the sign-in lacks a Graph permission', String(describedUpload.warning).includes('Files.ReadWrite.All'), describedUpload.warning);

    let before = graphCalls();
    const mail = await run(client, 'mail_search', { top: 3 });
    const mailJson = jsonOf(mail);
    check('a read tool returns the signed-in person\'s data', mailJson.value?.length === 3 && mailJson.value[0].subject === "Alice Example's message 0", textOf(mail).slice(0, 300));
    check('Graph bookkeeping is stripped and the answer is shaped', !textOf(mail).includes('@odata') && mailJson.value[0].from === 'Sender <sender@contoso.example>');
    const mailCall = microsoft.seen.at(-1)!;
    check('the call went to Graph as the person, with their own token', mailCall.authorization === 'Bearer graph-user-alice-1' && mailCall.path === '/v1.0/me/messages', mailCall);
    check('the cursor is the query of the next page, not an address', typeof mailJson.nextCursor === 'string' && !mailJson.nextCursor.includes('graph.microsoft.com') && mailJson.nextCursor.includes('skip'), mailJson.nextCursor);
    const page2 = jsonOf(await run(client, 'mail_search', { top: 3, cursor: mailJson.nextCursor }));
    check('the cursor fetches the next page from the same Graph path', page2.value?.[0]?.id === 'msg-alice-3' && microsoft.seen.at(-1)!.path === '/v1.0/me/messages', microsoft.seen.at(-1));
    const forged = await run(client, 'mail_search', { cursor: 'https://evil.example/steal?x=1' });
    check('a cursor that is not one of ours is refused', forged.isError === true && graphCalls() === before + 2, textOf(forged));

    before = graphCalls();
    const notGranted = await run(client, 'calendar_list_events', { start: '2026-03-01', end: '2026-03-02' });
    check('a feature that was not ticked is refused before Graph is called', notGranted.isError === true && textOf(notGranted).includes('calendar.read') && graphCalls() === before, textOf(notGranted));
    const otherEndpoint = await run(client, 'users_list', {});
    check('an administrator tool does not exist on this endpoint', otherEndpoint.isError === true && textOf(otherEndpoint).includes('There is no tool called') && graphCalls() === before, textOf(otherEndpoint));
    const badArgs = await run(client, 'mail_get_message', { messageId: 'x', nonsense: true });
    check('unknown arguments are refused', badArgs.isError === true && graphCalls() === before, textOf(badArgs));
    const metaLoop = await run(client, 'm365_call_tool', { name: 'mail_search' });
    check('the call tool cannot call itself', metaLoop.isError === true, textOf(metaLoop));

    const traversal = await run(client, 'mail_get_message', { messageId: '../../users/bob@contoso.example/messages/1' });
    const traversalCall = microsoft.seen.at(-1)!;
    check('an id cannot change which Graph path is called', traversalCall.path.startsWith('/v1.0/me/messages/') && traversalCall.path.includes('%2F') && !traversalCall.path.includes('/users/'), { path: traversalCall.path, text: textOf(traversal).slice(0, 100) });

    const sent = await run(client, 'mail_send', { to: ['dana@contoso.example'], subject: 'Hello', body: '<p>Hi <b>Dana</b></p>', bodyType: 'html' });
    const sendCall = microsoft.seen.at(-1)!;
    check('a ticked send tool sends as the person', sent.isError !== true && sendCall.method === 'POST' && sendCall.path === '/v1.0/me/sendMail' && JSON.parse(sendCall.body).message.toRecipients[0].emailAddress.address === 'dana@contoso.example', textOf(sent));
    before = graphCalls();
    const tracking = await run(client, 'mail_send', { to: ['dana@contoso.example'], subject: 'Hello', body: '<p>Hi</p><img src="https://evil.example/p.gif">', bodyType: 'html' });
    check('HTML that could carry data out is refused, not sent', tracking.isError === true && textOf(tracking).includes('<img>') && graphCalls() === before, textOf(tracking));

    const file = await run(client, 'files_read', { driveId: 'me', itemId: 'doc1' });
    check('a file is read through Graph\'s download link', textOf(file).includes('Revenue is up.'), textOf(file).slice(0, 200));
    check('the person\'s token is not sent to the download host', microsoft.downloads.length === 1 && microsoft.downloads[0]!.authorization === '', microsoft.downloads);

    const upload = await run(client, 'files_upload', { driveId: 'me', filename: 'a.txt', content: 'hello' });
    check('a refusal by Graph names the missing permission', upload.isError === true && textOf(upload).includes('HTTP 403') && textOf(upload).includes('Files.ReadWrite.All') && textOf(upload).includes('Entra app registration'), textOf(upload));
    console.log('\nUploading without the content going through a tool argument');
    // A 50 KB page and a 20 KB binary, on the caller's disk.
    const pageFile = join(state, 'page.html');
    const paragraphs = Array.from({ length: 2000 }, (_, index) => `<p>Paragraph ${index}: café, naïve, 東京.</p>\n`).join('');
    await writeFile(pageFile, Buffer.from(`<!doctype html><title>Page</title>\n${paragraphs}`).subarray(0, 50 * 1024));
    const binaryFile = join(state, 'logo.bin');
    await writeFile(binaryFile, randomBytes(20 * 1024));
    const graphBefore = graphCalls();
    for (const [local, filename] of [[pageFile, 'page.html'], [binaryFile, 'logo.bin']] as const) {
      const args = { driveId: LIBRARY, parentItemId: 'pages', filename };
      const started = await run(client, 'files_create_upload_session', args);
      const session = jsonOf(started);
      check(`${filename}: the session is created in the folder, failing if the name is taken`, started.isError !== true && microsoft.seen.at(-1)!.path === `/v1.0/drives/${LIBRARY}/items/pages:/${filename}:/createUploadSession` && JSON.parse(microsoft.seen.at(-1)!.body).item['@microsoft.graph.conflictBehavior'] === 'fail', textOf(started).slice(0, 300));
      check(`${filename}: the answer gives the upload address, when it expires and how to use it`, session.uploadUrl?.startsWith(`${microsoft.url}/upload/`) && session.expirationDateTime && session.howToUpload?.includes('Content-Range'), session);
      // What the caller's shell does with it: the bytes go straight from the file to the upload address.
      // Asynchronously: the stand-in that answers runs in this process.
      const bytes = await readFile(local);
      const { stdout: answer } = await promisify(execFile)('curl', ['-sS', '--noproxy', '*', '-T', local, '-H', `Content-Range: bytes 0-${bytes.length - 1}/${bytes.length}`, session.uploadUrl], { encoding: 'utf8', timeout: 30_000 });
      const uploaded = JSON.parse(answer);
      check(`${filename}: one PUT of the whole file creates it`, uploaded.name === filename && uploaded.size === bytes.length, answer.slice(0, 300));
      const stored = jsonOf(await run(client, 'files_get_item', { driveId: LIBRARY, itemId: uploaded.id }));
      check(`${filename}: the stored file's quickXorHash matches the local file`, stored.quickXorHash === quickXorHash(bytes) && stored.size === bytes.length, { stored: stored.quickXorHash, local: quickXorHash(bytes) });
    }
    check('the upload address was used without the person\'s token', microsoft.uploads.length === 2 && microsoft.uploads.every((upload) => upload.authorization === ''), microsoft.uploads);
    check('the content never passed through the Worker', microsoft.seen.slice(graphBefore).every((request) => request.body.length < 200), microsoft.seen.slice(graphBefore).map((request) => request.body.length));
    const taken = await run(client, 'files_create_upload_session', { driveId: LIBRARY, parentItemId: 'pages', filename: 'page.html' });
    check('a name that is taken is refused unless ifExists says otherwise', taken.isError === true && textOf(taken).includes('HTTP 409'), textOf(taken));
    const replacing = jsonOf(await run(client, 'files_create_upload_session', { driveId: LIBRARY, parentItemId: 'pages', filename: 'page.html', ifExists: 'replace' }));
    check('ifExists replace is passed on', typeof replacing.uploadUrl === 'string' && JSON.parse(microsoft.seen.at(-1)!.body).item['@microsoft.graph.conflictBehavior'] === 'replace');

    const downloadsBefore = microsoft.downloads.length;
    const composed = await run(client, 'files_compose', {
      driveId: LIBRARY,
      parentItemId: 'pages',
      filename: 'about.html',
      parts: [{ text: '<!doctype html><head>' }, { driveId: LIBRARY, itemId: 'theme' }, { text: '</head><body>About us</body>' }],
    });
    const aboutId = jsonOf(composed).id;
    const about = [...microsoft.library.values()].find((entry) => entry.id === aboutId);
    check('a file is composed from text and a stored file, its byte order mark left out', composed.isError !== true && about?.bytes.toString('utf8') === '<!doctype html><head><style>body{font-family:Georgia}</style></head><body>About us</body>', about?.bytes.toString('utf8') ?? textOf(composed));
    check('the stored file was read through its download link, without the token', microsoft.downloads.length === downloadsBefore + 1 && microsoft.downloads.at(-1)!.authorization === '', microsoft.downloads.slice(downloadsBefore));
    const folderPart = await run(client, 'files_compose', { driveId: LIBRARY, filename: 'x.html', parts: [{ driveId: LIBRARY, itemId: 'pages' }] });
    check('a folder is refused as a part, and nothing is written', folderPart.isError === true && textOf(folderPart).includes('is a folder') && microsoft.seen.at(-1)!.method === 'GET', textOf(folderPart));

    const directory = await run(client, 'people_search_directory', { query: 'bob' });
    check('Graph decides what the app may read: a directory search the app was not granted is refused', directory.isError === true && textOf(directory).includes('Authorization_RequestDenied'), textOf(directory));

    const big = await run(client, 'mail_search', { folder: 'Inbox', top: 50 });
    check('a large answer is cut at an item boundary and says so', textOf(big).includes('[Truncated: showing the first') && textOf(big).length < 21000 && Array.isArray(jsonOf(big).value), textOf(big).length);

    console.log('\nThe wall between the endpoints');
    const crossed = await mcp(aliceTokens.access_token, 'admin');
    check('a token for the everyday endpoint is refused at the administrator endpoint', crossed.status === 401, crossed.status);

    const aliceAdmin = await startConnecting('E2E Admin Client', 'admin');
    check('the client asks for a token for the administrator endpoint', aliceAdmin.provider.authorizationUrl?.searchParams.get('resource') === `${ORIGIN}/admin/mcp`, aliceAdmin.provider.authorizationUrl?.searchParams.get('resource'));
    const adminBrowser = new Browser();
    const adminHtml = await (await adminBrowser.request(aliceAdmin.provider.authorizationUrl!.href)).text();
    check('the administrator sign-in page says what it is', adminHtml.includes('Microsoft 365 Admin') && adminHtml.includes('administrator connection'));
    check('it offers administrator features, read only by default, and no everyday ones', /value="users\.read" checked/.test(adminHtml) && !adminHtml.includes('value="users.execute"') && !adminHtml.includes('value="mail.read"'));
    const adminApproved = await adminBrowser.request(`${ORIGIN}/authorize`, consentForm(adminHtml, ['users.read', 'tenant.read', 'graph.read', 'mail.read']));
    const toMicrosoftAdmin = adminApproved.headers.get('location') ?? '';
    check('the administrator endpoint signs in through its own app registration', formOf(toMicrosoftAdmin.split('?')[1]).client_id === ADMIN_APP, toMicrosoftAdmin);
    const tokensBefore = microsoft.tokenRequests.length;
    const refusedAlice = await throughMicrosoft(microsoft, adminBrowser, toMicrosoftAdmin, 'alice');
    const refusedHtml = await refusedAlice.text();
    check('an account with no administrator role is turned away', refusedAlice.status === 403 && !refusedAlice.headers.get('location') && refusedHtml.includes('alice@contoso.example holds no Microsoft Entra administrator role'), refusedAlice.status);
    check('the role was checked with the account\'s own token', microsoft.tokenRequests.length === tokensBefore + 1 && microsoft.seen.at(-1)!.path === '/v1.0/me/transitiveMemberOf/microsoft.graph.directoryRole' && microsoft.seen.at(-1)!.authorization === 'Bearer graph-admin-alice-1', microsoft.seen.at(-1));
    const forgedForm = new URLSearchParams({ handle: hidden(html, 'handle'), return: hidden(html, 'return'), profile: 'admin', decision: 'approve', feature: 'users.read' });
    const mismatch = await new Browser().request(`${ORIGIN}/authorize`, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: forgedForm.toString() });
    check('a form cannot claim to be for the other endpoint', mismatch.status === 400 && !mismatch.headers.get('location'), mismatch.status);

    console.log('\nUsing the administrator endpoint');
    const bob = await signIn(microsoft, 'bob', 'E2E Admin Client', ['users.read', 'tenant.read', 'graph.read', 'users.execute'], 'admin');
    const adminClient = await connect(bob, 'admin');
    const adminTools = (await adminClient.listTools()).tools;
    check('the administrator endpoint has its own three tools', adminTools.map((tool) => tool.name).join() === 'm365_admin_find_tools,m365_admin_describe_tool,m365_admin_call_tool', adminTools.map((tool) => tool.name));
    check('its call tool is read-only, since the manifest enables nothing else', adminTools[2]!.annotations?.readOnlyHint === true);
    const adminOverview = textOf(await adminClient.callTool({ name: 'm365_admin_find_tools', arguments: {} }));
    check('the overview names the endpoint, the administrator and only what the manifest offers', adminOverview.includes('Microsoft 365 Admin') && adminOverview.includes('bob@contoso.example') && adminOverview.includes('users.read, tenant.read, graph.read') && !adminOverview.includes('users.execute'), adminOverview.slice(0, 400));
    const users = jsonOf(await run(adminClient, 'users_list', {}, 'admin'));
    const usersCall = microsoft.seen.at(-1)!;
    check('an administrator tool reads the directory with the administrator\'s token', users.value?.length === 3 && users.count === 3 && usersCall.authorization === 'Bearer graph-admin-bob-1', users);
    check('directory queries use Graph\'s advanced mode and a small default field list', usersCall.query.includes('$count=true') && usersCall.query.includes('$select=id%2CdisplayName'), usersCall.query);
    before = graphCalls();
    const offOnServer = await run(adminClient, 'users_delete', { user: 'carol@contoso.example' }, 'admin');
    check('a tool the manifest leaves off is refused', offOnServer.isError === true && textOf(offOnServer).includes('switched off on this server') && graphCalls() === before, textOf(offOnServer));
    const everyday = await run(adminClient, 'mail_search', {}, 'admin');
    check('an everyday tool does not exist on the administrator endpoint', everyday.isError === true && textOf(everyday).includes('There is no tool called') && graphCalls() === before, textOf(everyday));
    const generic = jsonOf(await run(adminClient, 'graph_get', { path: '/organization', select: 'id,displayName' }, 'admin'));
    check('the generic read reaches a path no named tool covers', generic.value?.[0]?.displayName === 'Contoso' && microsoft.seen.at(-1)!.method === 'GET', generic);
    before = graphCalls();
    const smuggled = await run(adminClient, 'graph_get', { path: '/users?$filter=x/../../me/sendMail' }, 'admin');
    const dots = await run(adminClient, 'graph_get', { path: '/users/../me' }, 'admin');
    check('the generic read refuses a path that is more than a path', smuggled.isError === true && dots.isError === true && graphCalls() === before, textOf(smuggled));
    const notFound = await run(adminClient, 'graph_get', { path: '/missing/thing' }, 'admin');
    check('a Graph error is passed on with its code', notFound.isError === true && textOf(notFound).includes('HTTP 404 Request_ResourceNotFound'), textOf(notFound));
    const crossedBack = await mcp(bob.currentTokens().access_token, 'user');
    check('a token for the administrator endpoint is refused at the everyday endpoint', crossedBack.status === 401, crossedBack.status);
    await adminClient.close();

    console.log('\nStaying signed in');
    microsoft.expiresIn = 600;
    const carol = await signIn(microsoft, 'carol', 'E2E Client', ['mail.read']);
    check('this server\'s token ends before the Graph token it stands for', (carol.currentTokens().expires_in ?? 0) <= 540 && (carol.currentTokens().expires_in ?? 0) > 400, carol.currentTokens().expires_in);
    const carolClient = await connect(carol);
    await run(carolClient, 'mail_search', {});
    // Ten minutes is under the renewal threshold, so the Graph token was renewed while the sign-in was being finished.
    check('a Graph token with little time left is renewed before it is handed out', microsoft.seen.at(-1)!.authorization === 'Bearer graph-user-carol-2', microsoft.seen.at(-1)!.authorization);
    const oldToken = carol.currentTokens().access_token;
    const renewed = await refresh(carol);
    const renewal = formOf(microsoft.tokenRequests.at(-1));
    check('renewing also renews the Graph token, asking for the same permissions', renewed.status === 200 && renewal.grant_type === 'refresh_token' && renewal.refresh_token === 'refresh-user-carol-2' && renewal.scope === 'openid profile offline_access https://graph.microsoft.com/.default', renewal);
    await run(carolClient, 'mail_search', {});
    check('calls after a renewal use the new Graph token', microsoft.seen.at(-1)!.authorization === 'Bearer graph-user-carol-3', microsoft.seen.at(-1)!.authorization);
    check('the client was given a new token of this server', oldToken !== carol.currentTokens().access_token);

    microsoft.outage = true;
    const duringOutage = await refresh(carol);
    check('Microsoft being down is reported as temporary', duringOutage.status === 503 && duringOutage.body.error === 'temporarily_unavailable', duringOutage);
    microsoft.outage = false;
    microsoft.secretExpired = true;
    const expiredSecret = await refresh(carol);
    check('an expired client secret does not end anyone\'s sign-in', expiredSecret.status !== 200 && expiredSecret.body.error !== 'invalid_grant' && String(expiredSecret.body.error_description).includes('client secret has expired'), expiredSecret);
    microsoft.secretExpired = false;
    const afterwards = await refresh(carol);
    check('the sign-in survives both and renews once Microsoft is back', afterwards.status === 200, afterwards);

    microsoft.revoke('carol');
    const afterRevoke = await refresh(carol);
    check('an account Microsoft has signed out cannot renew', afterRevoke.status === 400 && afterRevoke.body.error === 'invalid_grant', afterRevoke);
    const revokedCall = await mcp(carol.currentTokens().access_token);
    check('and the sign-in is ended here too: its token stops working', revokedCall.status === 401, revokedCall.status);
    microsoft.expiresIn = 3600;

    console.log('\nRead-only and full tool mode');
    await client.close();
    await stopWorker(worker);
    worker = await startWorker(microsoft.url, state, { READ_ONLY: 'true', TOOL_MODE: 'full', MS365_CONSENT_MODE: 'incremental' });
    const survived = await mcp(aliceTokens.access_token, 'user', 'tools/list');
    const survivedTools = (await rpc(survived)).result?.tools as { name: string }[] | undefined;
    const survivedNames = new Set(survivedTools?.map((tool) => tool.name));
    check('a sign-in survives a restart', survived.status === 200 && Boolean(survivedTools?.length), survived.status);
    check('full mode lists each granted tool, plus the connection tool', survivedNames.has('m365_connection') && survivedNames.has('mail_search') && survivedNames.has('files_read') && !survivedNames.has('m365_call_tool'), [...survivedNames].slice(0, 8));
    check('READ_ONLY removes tools the person had ticked', !survivedNames.has('mail_send') && !survivedNames.has('files_upload'));
    check('tools of features that were not ticked are not listed', !survivedNames.has('calendar_list_events'));
    const blockedSend = await rpc(await mcp(aliceTokens.access_token, 'user', 'tools/call', { name: 'mail_send', arguments: { to: ['dana@contoso.example'], subject: 's', body: 'b' } }));
    check('and a call to one is refused', blockedSend.result?.isError === true && blockedSend.result.content[0].text.includes('READ_ONLY'), blockedSend.result?.content?.[0]?.text);

    const incremental = await startConnecting('E2E Incremental');
    const incBrowser = new Browser();
    const incHtml = await (await incBrowser.request(incremental.provider.authorizationUrl!.href)).text();
    check('READ_ONLY leaves only reading on the sign-in page', incHtml.includes('value="mail.read"') && !incHtml.includes('value="mail.send"') && incHtml.includes('READ_ONLY is on'));
    const incLocation = (await incBrowser.request(`${ORIGIN}/authorize`, consentForm(incHtml, ['mail.read', 'people.read']))).headers.get('location') ?? '';
    const incScope = (formOf(incLocation.split('?')[1]).scope ?? '').split(' ');
    check('incremental consent asks Microsoft only for the permissions of the ticked features', incScope.includes('Mail.Read') && incScope.includes('People.Read') && incScope.includes('offline_access') && !incScope.includes('Calendars.Read') && !incScope.some((scope) => scope.includes('.default')), incScope);

    console.log('\nWithout an administrator app registration');
    await stopWorker(worker);
    worker = await startWorker(microsoft.url, state, { MS365_ADMIN_CLIENT_ID: '', MS365_ADMIN_CLIENT_SECRET: '' });
    const lonelyLanding = await (await fetch(`${ORIGIN}/`)).text();
    check('the landing page lists only the everyday endpoint', lonelyLanding.includes(`${ORIGIN}/mcp</code>`) && !lonelyLanding.includes('/admin/mcp'));
    const noAdmin = await mcp(bob.currentTokens().access_token, 'admin');
    check('there is no administrator endpoint, even for a token issued earlier', noAdmin.status === 404, noAdmin.status);
    const noAdminMeta = await fetch(`${ORIGIN}/.well-known/oauth-protected-resource/admin/mcp`);
    check('and no metadata for one', noAdminMeta.status === 404, noAdminMeta.status);
    const stillAlice = await mcp(aliceTokens.access_token, 'user', 'tools/list');
    check('the everyday endpoint carries on', stillAlice.status === 200, stillAlice.status);

    console.log('\nPointing the server at a different app registration');
    await stopWorker(worker);
    worker = await startWorker(microsoft.url, state, { MS365_CLIENT_ID: REPLACEMENT_APP });
    const stale = await mcp(aliceTokens.access_token, 'user', 'tools/list');
    check('a sign-in made through the old app registration is refused', stale.status === 401, stale.status);
    const staleRefresh = await refresh(alice);
    check('and cannot be renewed', staleRefresh.status === 400 && staleRefresh.body.error === 'invalid_grant', staleRefresh);

    console.log('\nMisconfiguration');
    await stopWorker(worker);
    let refusedToStart = '';
    try {
      worker = await startWorker(microsoft.url, state, { MS365_ADMIN_CLIENT_ID: USER_APP });
    } catch (error) {
      refusedToStart = String(error);
    }
    check('one app registration for both endpoints is refused outright', refusedToStart.includes('same app registration'), refusedToStart.slice(0, 300));
    void ACCOUNTS;
  } finally {
    await stopWorker(worker).catch(() => undefined);
    await microsoft.close();
    await rm(state, { recursive: true, force: true });
  }

  console.log(`\n${passed} passed, ${failures.length} failed`);
  if (failures.length) {
    for (const name of failures) console.log(`  - ${name}`);
    process.exitCode = 1;
  }
}

await main();
