/**
 * A stand-in for Microsoft: an Entra ID tenant that signs accounts in with the authorization
 * code grant for two app registrations, and a Microsoft Graph that answers a few endpoints with
 * what each account may see. Records every request.
 */
import { createHash, randomUUID } from 'node:crypto';
import { createServer, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { quickXorHash } from './quickxorhash.ts';

export interface SeenRequest {
  method: string;
  path: string;
  query: string;
  authorization: string;
  body: string;
}

export const TENANT = '11111111-2222-4333-8444-555555555555';
export const USER_APP = 'aaaaaaaa-1111-4000-8000-000000000001';
export const ADMIN_APP = 'aaaaaaaa-1111-4000-8000-000000000002';
/** Another app registration in the same tenant, for when the server is pointed at a new one. */
export const REPLACEMENT_APP = 'aaaaaaaa-1111-4000-8000-000000000003';
export const SECRETS: Record<string, string> = { [USER_APP]: 'e2e-user-app-secret', [ADMIN_APP]: 'e2e-admin-app-secret', [REPLACEMENT_APP]: 'e2e-user-app-secret' };

interface Account {
  id: string;
  upn: string;
  name: string;
  roles: string[];
}

export const ACCOUNTS: Record<string, Account> = {
  alice: { id: '00000000-aaaa-4000-8000-00000000a11c', upn: 'alice@contoso.example', name: 'Alice Example', roles: [] },
  bob: { id: '00000000-aaaa-4000-8000-0000000000b0', upn: 'bob@contoso.example', name: 'Bob Admin', roles: ['Global Administrator'] },
  carol: { id: '00000000-aaaa-4000-8000-00000000ca01', upn: 'carol@contoso.example', name: 'Carol Example', roles: [] },
};

/** A file or folder in the SharePoint library the stand-in keeps. */
export interface StoredItem {
  id: string;
  name: string;
  parent: string;
  folder?: boolean;
  bytes: Buffer;
}

/** The SharePoint document library the stand-in keeps, by its drive id. */
export const LIBRARY = 'b!site-library';

export interface MockMicrosoft {
  url: string;
  /** Graph requests, in order. */
  seen: SeenRequest[];
  /** Requests for pre-authenticated download links, with whatever Authorization header came with them. */
  downloads: { path: string; authorization: string }[];
  /** Requests to upload session addresses, as a caller's shell sends them. */
  uploads: { path: string; authorization: string; contentRange: string; size: number }[];
  /** The items of the SharePoint library, by id. */
  library: Map<string, StoredItem>;
  /** Bodies posted to the token endpoint, in order. */
  tokenRequests: string[];
  /** Query strings of the visits to the sign-in page, in order. */
  authorizeRequests: string[];
  /** Who is at the keyboard: the account the next visit to the sign-in page signs in as. Unset, the visit is refused. */
  account: string | undefined;
  /** Lifetime, in seconds, of the access tokens issued from now on. */
  expiresIn: number;
  /** While true the token endpoint answers 503. */
  outage: boolean;
  /** While true the token endpoint refuses the server's own credentials, as after a client secret expired. */
  secretExpired: boolean;
  /** What ".default" resolves to for each app registration: the delegated permissions an administrator consented to. */
  consented: Record<string, string[]>;
  /** Ends an account's sessions: its tokens stop working and cannot be renewed. */
  revoke(account: string): void;
  close(): Promise<void>;
}

interface PendingCode {
  account: string;
  clientId: string;
  redirectUri: string;
  challenge: string;
  scope: string;
}

interface Session {
  account: string;
  clientId: string;
  scope: string;
}

const OIDC = new Set(['openid', 'profile', 'email', 'offline_access']);

function unsignedJwt(claims: Record<string, unknown>): string {
  const part = (value: unknown) => Buffer.from(JSON.stringify(value)).toString('base64url');
  return `${part({ alg: 'none', typ: 'JWT' })}.${part(claims)}.`;
}

export async function startMockMicrosoft(options: { redirectUris: string[] }): Promise<MockMicrosoft> {
  const codes = new Map<string, PendingCode>();
  const refreshTokens = new Map<string, Session>();
  const accessTokens = new Map<string, { account: string; clientId: string; scopes: string[]; expiresAt: number }>();
  const issued = new Map<string, number>();
  const revoked = new Set<string>();

  const mock: MockMicrosoft = {
    url: '',
    seen: [],
    downloads: [],
    uploads: [],
    library: new Map([
      ['root', { id: 'root', name: 'root', parent: '', folder: true, bytes: Buffer.alloc(0) }],
      ['pages', { id: 'pages', name: 'Pages', parent: 'root', folder: true, bytes: Buffer.alloc(0) }],
      // Saved by an editor that starts its files with a byte order mark.
      ['theme', { id: 'theme', name: 'theme.html', parent: 'root', bytes: Buffer.from('\ufeff<style>body{font-family:Georgia}</style>') }],
    ]),
    tokenRequests: [],
    authorizeRequests: [],
    account: undefined,
    expiresIn: 3600,
    outage: false,
    secretExpired: false,
    consented: {
      // Deliberately without Files.ReadWrite.All, so a write to files is refused for want of a permission.
      [USER_APP]: ['User.Read', 'Mail.ReadWrite', 'Mail.Send', 'Calendars.ReadWrite', 'Files.Read.All', 'People.Read'],
      [REPLACEMENT_APP]: ['User.Read', 'Mail.ReadWrite'],
      [ADMIN_APP]: ['User.Read', 'User.Read.All', 'Group.Read.All', 'Organization.Read.All', 'RoleManagement.Read.Directory', 'AuditLog.Read.All'],
    },
    revoke: (account) => void revoked.add(account),
    close: () => new Promise((resolve) => server.close(() => resolve())),
  };

  /** New tokens for a session. The refresh token replaces any the session had: Entra rotates them too. */
  function issue(session: Session): Record<string, unknown> {
    const key = `${session.clientId === ADMIN_APP ? 'admin' : 'user'}-${session.account}`;
    const count = (issued.get(key) ?? 0) + 1;
    issued.set(key, count);
    const requested = session.scope.split(' ').filter((entry) => !OIDC.has(entry));
    const scopes = requested.some((entry) => entry.endsWith('/.default')) ? mock.consented[session.clientId] ?? [] : requested.map((entry) => entry.replace('https://graph.microsoft.com/', ''));
    const accessToken = `graph-${key}-${count}`;
    accessTokens.set(accessToken, { account: session.account, clientId: session.clientId, scopes, expiresAt: Date.now() + mock.expiresIn * 1000 });
    const refreshToken = `refresh-${key}-${count}`;
    refreshTokens.set(refreshToken, session);
    const account = ACCOUNTS[session.account]!;
    return {
      token_type: 'Bearer',
      access_token: accessToken,
      refresh_token: refreshToken,
      expires_in: mock.expiresIn,
      scope: ['openid', 'profile', ...scopes.map((scope) => `https://graph.microsoft.com/${scope}`)].join(' '),
      id_token: unsignedJwt({ aud: session.clientId, tid: TENANT, oid: account.id, preferred_username: account.upn, name: account.name }),
    };
  }

  /** Upload sessions handed out and not finished, by the id in their address. */
  const sessions = new Map<string, { parent: string; name: string; conflict: string; received: Buffer[]; size: number }>();

  function libraryItem(entry: StoredItem): Record<string, unknown> {
    return {
      id: entry.id,
      name: entry.name,
      ...(entry.folder
        ? { folder: { childCount: [...mock.library.values()].filter((other) => other.parent === entry.id).length } }
        : { size: entry.bytes.length, file: { mimeType: 'application/octet-stream', hashes: { quickXorHash: quickXorHash(entry.bytes) } } }),
      parentReference: { driveId: LIBRARY, id: entry.parent },
      webUrl: `https://contoso.sharepoint.example/sites/web/${encodeURIComponent(entry.name)}`,
      lastModifiedDateTime: new Date().toISOString(),
    };
  }

  /** Puts a file in a folder as SharePoint would: fails, replaces or renames when the name is taken. Undefined when it failed. */
  function store(parent: string, name: string, conflict: string, bytes: Buffer): StoredItem | undefined {
    const taken = [...mock.library.values()].find((entry) => entry.parent === parent && entry.name.toLowerCase() === name.toLowerCase());
    if (taken && conflict === 'fail') return undefined;
    if (taken && conflict === 'replace') {
      taken.bytes = bytes;
      return taken;
    }
    let finalName = name;
    for (let copy = 1; taken && [...mock.library.values()].some((entry) => entry.parent === parent && entry.name === finalName); copy++) finalName = name.replace(/(\.[^.]*)?$/, ` ${copy}$1`);
    const entry: StoredItem = { id: `item-${randomUUID()}`, name: finalName, parent, bytes };
    mock.library.set(entry.id, entry);
    return entry;
  }

  const server: Server = createServer(async (request, response) => {
    const chunks: Buffer[] = [];
    for await (const chunk of request) chunks.push(chunk as Buffer);
    const raw = Buffer.concat(chunks);
    const body = raw.toString('utf8');
    const url = new URL(request.url ?? '/', 'http://mock');
    const json = (status: number, value: unknown, headers: Record<string, string> = {}) => {
      response.writeHead(status, { 'Content-Type': 'application/json', ...headers });
      response.end(JSON.stringify(value));
    };
    const graphError = (status: number, code: string, message: string) => json(status, { error: { code, message, innerError: { 'request-id': randomUUID() } } });

    // --- Entra ID -----------------------------------------------------------
    if (url.pathname === `/${TENANT}/oauth2/v2.0/authorize` && request.method === 'GET') {
      mock.authorizeRequests.push(url.search);
      const query = url.searchParams;
      const clientId = query.get('client_id') ?? '';
      const redirectUri = query.get('redirect_uri') ?? '';
      const scope = query.get('scope') ?? '';
      if (!(clientId in SECRETS) || !options.redirectUris.includes(redirectUri) || query.get('response_type') !== 'code' || !scope || query.get('code_challenge_method') !== 'S256') {
        response.writeHead(400, { 'Content-Type': 'text/html' });
        return response.end('AADSTS900144: The request is not valid.');
      }
      const back = new URL(redirectUri);
      back.searchParams.set('state', query.get('state') ?? '');
      if (!mock.account || revoked.has(mock.account)) {
        back.searchParams.set('error', 'access_denied');
      } else {
        const code = randomUUID();
        codes.set(code, { account: mock.account, clientId, redirectUri, challenge: query.get('code_challenge') ?? '', scope });
        back.searchParams.set('code', code);
      }
      response.writeHead(302, { Location: back.href });
      return response.end();
    }

    if (url.pathname === `/${TENANT}/oauth2/v2.0/token` && request.method === 'POST') {
      mock.tokenRequests.push(body);
      if (mock.outage) return json(503, { error: 'temporarily_unavailable', error_description: 'AADSTS90033: A transient error has occurred.' });
      const form = new URLSearchParams(body);
      const clientId = form.get('client_id') ?? '';
      if (mock.secretExpired) {
        return json(401, { error: 'invalid_client', error_description: 'AADSTS7000222: The provided client secret keys for app are expired.', error_codes: [7000222] });
      }
      if (!(clientId in SECRETS) || form.get('client_secret') !== SECRETS[clientId]) {
        return json(401, { error: 'invalid_client', error_description: 'AADSTS7000215: Invalid client secret provided.', error_codes: [7000215] });
      }
      if (form.get('grant_type') === 'authorization_code') {
        const code = form.get('code') ?? '';
        const pending = codes.get(code);
        codes.delete(code); // works once
        const challenge = createHash('sha256').update(form.get('code_verifier') ?? '').digest('base64url');
        if (!pending || pending.clientId !== clientId || pending.redirectUri !== form.get('redirect_uri') || pending.challenge !== challenge) {
          return json(400, { error: 'invalid_grant', error_description: 'AADSTS70008: The provided authorization code is not valid.', error_codes: [70008] });
        }
        return json(200, issue({ account: pending.account, clientId, scope: pending.scope }));
      }
      if (form.get('grant_type') === 'refresh_token') {
        const token = form.get('refresh_token') ?? '';
        const session = refreshTokens.get(token);
        if (!session || session.clientId !== clientId || revoked.has(session.account)) {
          return json(400, { error: 'invalid_grant', error_description: 'AADSTS50173: The provided grant has expired due to it being revoked.', error_codes: [50173] });
        }
        refreshTokens.delete(token); // replaced by the one issued now
        return json(200, issue(session));
      }
      return json(400, { error: 'unsupported_grant_type' });
    }

    // --- pre-authenticated download links -----------------------------------
    if (url.pathname.startsWith('/download/')) {
      mock.downloads.push({ path: url.pathname, authorization: request.headers.authorization ?? '' });
      const stored = mock.library.get(url.pathname.slice('/download/'.length));
      if (stored) {
        response.writeHead(200, { 'Content-Type': 'application/octet-stream' });
        return response.end(stored.bytes);
      }
      response.writeHead(200, { 'Content-Type': 'text/plain; charset=utf-8' });
      return response.end('Quarterly notes.\nRevenue is up.');
    }

    // --- upload session addresses: no token, the address is the credential -----
    if (url.pathname.startsWith('/upload/') && request.method === 'PUT') {
      const contentRange = String(request.headers['content-range'] ?? '');
      mock.uploads.push({ path: url.pathname, authorization: request.headers.authorization ?? '', contentRange, size: raw.length });
      const session = sessions.get(url.pathname.slice('/upload/'.length));
      if (!session) return graphError(404, 'itemNotFound', 'The upload session was not found.');
      if (request.headers.authorization) return graphError(401, 'unauthenticated', 'An upload session address must be used without an Authorization header.');
      const range = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(contentRange);
      const received = session.received.reduce((sum, chunk) => sum + chunk.length, 0);
      if (!range || Number(range[1]) !== received || Number(range[2]) - Number(range[1]) + 1 !== raw.length || (session.size && session.size !== Number(range[3]))) {
        return graphError(416, 'invalidRange', 'The Content-Range header does not match the bytes sent.');
      }
      session.size = Number(range[3]);
      session.received.push(raw);
      if (Number(range[2]) + 1 < session.size) return json(202, { expirationDateTime: '2026-12-31T00:00:00Z', nextExpectedRanges: [`${Number(range[2]) + 1}-`] });
      sessions.delete(url.pathname.slice('/upload/'.length));
      const entry = store(session.parent, session.name, session.conflict, Buffer.concat(session.received));
      if (!entry) return graphError(409, 'nameAlreadyExists', 'The specified item name already exists.');
      return json(201, libraryItem(entry));
    }

    // --- Microsoft Graph ----------------------------------------------------
    const authorization = request.headers.authorization ?? '';
    mock.seen.push({ method: request.method ?? '', path: url.pathname, query: url.search, authorization, body });
    const token = accessTokens.get(authorization.replace(/^Bearer /, ''));
    if (!token || token.expiresAt <= Date.now() || revoked.has(token.account)) return graphError(401, 'InvalidAuthenticationToken', 'Access token has expired or is not yet valid.');
    const account = ACCOUNTS[token.account]!;
    const admin = token.clientId === ADMIN_APP;
    const path = url.pathname.replace(/^\/(v1\.0|beta)/, '');
    const query = url.searchParams;

    if (path === '/me' && request.method === 'GET') {
      return json(200, { '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#users/$entity', id: account.id, displayName: account.name, userPrincipalName: account.upn, mail: account.upn });
    }
    if (path === '/me/transitiveMemberOf/microsoft.graph.directoryRole') {
      return json(200, { '@odata.count': account.roles.length, value: account.roles.map((name) => ({ '@odata.type': '#microsoft.graph.directoryRole', id: randomUUID(), displayName: name })) });
    }
    if (path === '/me/messages' && request.method === 'GET') {
      const skip = Number(query.get('$skip') ?? 0);
      const value = Array.from({ length: 3 }, (_, index) => ({
        '@odata.etag': 'W/"abc"',
        id: `msg-${token.account}-${skip + index}`,
        subject: `${account.name}'s message ${skip + index}`,
        from: { emailAddress: { name: 'Sender', address: 'sender@contoso.example' } },
        toRecipients: [{ emailAddress: { name: account.name, address: account.upn } }],
        receivedDateTime: '2026-03-01T10:00:00Z',
        isRead: false,
        hasAttachments: false,
        bodyPreview: 'Hello',
      }));
      return json(200, {
        '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#users(...)/messages',
        ...(skip === 0 ? { '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/messages?%24top=3&%24skip=3` } : {}),
        value,
      });
    }
    if (path === '/me/mailFolders/inbox/messages') {
      // Large on purpose, to exercise the response size limit.
      return json(200, { value: Array.from({ length: 50 }, (_, index) => ({ id: `big-${index}`, subject: `Big ${index}`, bodyPreview: 'x'.repeat(2000) })) });
    }
    if (path === '/me/sendMail' && request.method === 'POST') {
      response.writeHead(202);
      return response.end();
    }
    if (path === '/me/drive/items/doc1' && request.method === 'GET') return json(200, { id: 'doc1', name: 'notes.txt', size: 31, file: { mimeType: 'text/plain' } });
    if (path === '/me/drive/items/doc1/content' && request.method === 'GET') {
      response.writeHead(302, { Location: `${mock.url}/download/doc1` });
      return response.end();
    }
    if (request.method === 'PUT' && path.startsWith('/me/drive/')) return graphError(403, 'accessDenied', 'Access denied');

    // A SharePoint library. Unlike the person's own OneDrive above, writes to it are allowed.
    const write = new RegExp(`^/drives/${LIBRARY}/(?:root|items/([^/:]+)):/([^/:]+):/(createUploadSession|content)$`).exec(path);
    if (write) {
      const parent = write[1] ?? 'root';
      const name = decodeURIComponent(write[2]!);
      if (!mock.library.get(parent)?.folder) return graphError(404, 'itemNotFound', 'The resource could not be found.');
      if (write[3] === 'createUploadSession' && request.method === 'POST') {
        const conflict = JSON.parse(body || '{}')?.item?.['@microsoft.graph.conflictBehavior'] ?? 'replace';
        if (conflict === 'fail' && [...mock.library.values()].some((entry) => entry.parent === parent && entry.name.toLowerCase() === name.toLowerCase())) {
          return graphError(409, 'nameAlreadyExists', 'The specified item name already exists.');
        }
        const id = randomUUID();
        sessions.set(id, { parent, name, conflict, received: [], size: 0 });
        return json(200, { '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#microsoft.graph.uploadSession', uploadUrl: `${mock.url}/upload/${id}`, expirationDateTime: '2026-12-31T00:00:00Z', nextExpectedRanges: ['0-'] });
      }
      if (write[3] === 'content' && request.method === 'PUT') {
        const entry = store(parent, name, query.get('@microsoft.graph.conflictBehavior') ?? 'replace', raw);
        return entry ? json(201, libraryItem(entry)) : graphError(409, 'nameAlreadyExists', 'The specified item name already exists.');
      }
    }
    const read = new RegExp(`^/drives/${LIBRARY}/items/([^/:]+)(/content)?$`).exec(path);
    if (read && request.method === 'GET') {
      const entry = mock.library.get(decodeURIComponent(read[1]!));
      if (!entry) return graphError(404, 'itemNotFound', 'The resource could not be found.');
      if (!read[2]) return json(200, libraryItem(entry));
      response.writeHead(302, { Location: `${mock.url}/download/${entry.id}` });
      return response.end();
    }
    if (path === '/users' && request.method === 'GET') {
      // The everyday app registration was never granted directory-wide reads.
      if (!admin) return graphError(403, 'Authorization_RequestDenied', 'Insufficient privileges to complete the operation.');
      return json(200, { '@odata.count': 3, value: Object.values(ACCOUNTS).map((entry) => ({ id: entry.id, displayName: entry.name, userPrincipalName: entry.upn, accountEnabled: true })) });
    }
    if (path === '/organization') return json(200, { value: [{ id: TENANT, displayName: 'Contoso', verifiedDomains: [{ name: 'contoso.example', isDefault: true }] }] });
    if (path.startsWith('/missing')) return graphError(404, 'Request_ResourceNotFound', 'Resource does not exist.');
    return json(200, { echo: { method: request.method, path: url.pathname, query: url.search } });
  });

  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  mock.url = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
  return mock;
}
