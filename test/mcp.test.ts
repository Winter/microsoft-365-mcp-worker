import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { TOOLS } from '../src/catalog/index.ts';
import { callTool, listTools, metaNames } from '../src/mcp.ts';
import { fakeMicrosoft, grantFor, graphFailure, ME, testConfig, textOf, type Call } from './helpers.ts';

let log: ReturnType<typeof vi.spyOn>;
let errors: ReturnType<typeof vi.spyOn>;

beforeEach(() => {
  log = vi.spyOn(console, 'log').mockImplementation(() => {});
  errors = vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => {
  log.mockRestore();
  errors.mockRestore();
});

/** Calls a tool with every feature of its endpoint granted, against a scripted Graph. */
async function run(name: string, args: unknown, route?: (call: Call) => unknown, options: { features?: string[]; scopes?: string[]; config?: Parameters<typeof testConfig>[0] } = {}) {
  const microsoft = fakeMicrosoft(route);
  const config = testConfig({ fetch: microsoft.fetch, ...options.config });
  const profile = TOOLS.find((tool) => tool.name === name)?.profile ?? (name.startsWith('m365_admin') ? 'admin' : 'user');
  const result = await callTool(config, grantFor(config, profile, options.features, options.scopes), name, args);
  return { result, text: textOf(result), calls: microsoft.calls, json: () => JSON.parse(textOf(result).split('\n\n')[0]!) };
}

const audits = () => log.mock.calls.map((call: unknown[]) => JSON.parse(String(call[0])));

describe('listTools', () => {
  it('lists three tools per endpoint in compact mode, however many are behind them', () => {
    const config = testConfig();
    expect(listTools(config, grantFor(config, 'user')).map((tool) => tool.name)).toEqual(['m365_find_tools', 'm365_describe_tool', 'm365_call_tool']);
    expect(listTools(config, grantFor(config, 'admin')).map((tool) => tool.name)).toEqual(['m365_admin_find_tools', 'm365_admin_describe_tool', 'm365_admin_call_tool']);
    expect(JSON.stringify(listTools(config, grantFor(config, 'user'))).length).toBeLessThan(3000);
  });

  it('marks the call tool read-only only when the connection can change nothing', () => {
    const config = testConfig();
    const call = (features?: string[]) => listTools(config, grantFor(config, 'user', features)).find((tool) => tool.name === 'm365_call_tool')!;
    expect(call().annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true });
    expect(call(['mail.read', 'files.read']).annotations).toMatchObject({ readOnlyHint: true });
    expect(call(['mail.read']).description).toContain('only run read tools');
  });

  it('lists only what the connection was granted in full mode, and only its own endpoint', () => {
    const config = testConfig({ toolMode: 'full' });
    const user = listTools(config, grantFor(config, 'user', ['mail.read', 'calendar.read'])).map((tool) => tool.name);
    expect(user[0]).toBe('m365_connection');
    expect(user).toContain('mail_search');
    expect(user).toContain('calendar_list_events');
    expect(user).not.toContain('mail_send');
    expect(user).not.toContain('files_search');
    expect(user).not.toContain('users_list');
    const admin = listTools(config, grantFor(config, 'admin')).map((tool) => tool.name);
    expect(admin).toContain('users_list');
    expect(admin).not.toContain('mail_search');
    expect(admin).toHaveLength(1 + TOOLS.filter((tool) => tool.profile === 'admin').length);
  });

  it('tags every tool with its risk, and says why when it is high or critical', () => {
    const config = testConfig({ toolMode: 'full' });
    const tools = listTools(config, grantFor(config, 'admin'));
    expect(tools.find((tool) => tool.name === 'users_list')!.description).toMatch(/\[read, medium risk\]$/);
    const reset = tools.find((tool) => tool.name === 'users_reset_password')!.description;
    expect(reset).toMatch(/Risk: Hands the assistant a working password.*\[execute, critical risk\]$/);
    const compact = listTools(testConfig(), grantFor(testConfig(), 'user'));
    expect(compact.find((tool) => tool.name === 'm365_find_tools')).toBeDefined();
  });

  it('gives every listed tool a closed schema and honest hints', () => {
    const config = testConfig({ toolMode: 'full' });
    for (const profile of ['user', 'admin'] as const) {
      for (const tool of listTools(config, grantFor(config, profile))) {
        expect(tool.inputSchema.additionalProperties, tool.name).toBe(false);
        const source = TOOLS.find((entry) => entry.name === tool.name);
        if (source) expect(tool.annotations.readOnlyHint, tool.name).toBe(source.access === 'read');
      }
    }
  });
});

describe('finding and describing tools', () => {
  it('gives an overview with no arguments, without calling Microsoft', async () => {
    const { text, calls } = await run('m365_find_tools', {});
    expect(text).toContain('Signed in as Alice Example <alice@contoso.example>');
    expect(text).toMatch(/mail: \d+ tools \(read, write, send, delete; up to high risk\)/);
    expect(text).toMatch(/people: \d+ tools \(read; up to low risk\)/);
    expect(text).not.toContain('users:');
    expect(calls).toEqual([]);
  });

  it('shows only the tools the connection may call, and says why the others are missing', async () => {
    const { text } = await run('m365_find_tools', { query: 'send email' }, undefined, { features: ['mail.read'] });
    expect(text).toContain('Matching but not available to this connection');
    expect(text).toMatch(/mail_send \[send, high risk\]: this connection was not granted "mail.send"/);
    expect(text).not.toMatch(/^\s+mail_send\(/m);
  });

  it('never shows the other endpoint\'s tools, by search or by name', async () => {
    expect((await run('m365_find_tools', { query: 'reset password users' })).text).not.toContain('users_reset_password');
    const described = await run('m365_describe_tool', { name: 'users_list' });
    expect(described.result.isError).toBe(true);
    expect(described.text).toContain('There is no tool called "users_list"');
    expect((await run('m365_admin_describe_tool', { name: 'mail_search' })).result.isError).toBe(true);
    expect((await run('m365_find_tools', { category: 'users' })).result.isError).toBe(true);
  });

  it('filters by category and access', async () => {
    const { text } = await run('m365_find_tools', { category: 'mail', access: 'delete', limit: 40 });
    const found = [...text.matchAll(/^\s+(\w+)\(/gm)].map((match) => match[1]);
    expect(text).toMatch(/mail_trash_messages\(messageIds\*\) \[delete, medium risk\]/);
    expect(found.sort()).toEqual(TOOLS.filter((tool) => tool.category === 'mail' && tool.access === 'delete').map((tool) => tool.name).sort());
  });

  it('describes a tool with its full schema, and warns when the sign-in lacks a permission', async () => {
    const described = await run('m365_describe_tool', { name: 'mail_send' }, undefined, { scopes: ['Mail.Read', 'User.Read'] });
    const body = JSON.parse(described.text);
    expect(body).toMatchObject({ name: 'mail_send', access: 'send', risk: 'high', category: 'mail' });
    expect(body.riskMeaning).toContain('Sends as you');
    expect(body.arguments.required).toEqual(['to', 'subject', 'body']);
    expect(body.warning).toContain('Mail.Send');
    expect(JSON.parse((await run('m365_describe_tool', { name: 'mail_send' }, undefined, { scopes: ['Mail.Send'] })).text).warning).toBeUndefined();
  });

  it('reports the connection, including what is off and why', async () => {
    const { text } = await run('m365_connection', { includeUnavailable: true }, undefined, { features: ['mail.read'], scopes: ['Mail.Read'], config: { readOnly: true } });
    expect(text).toContain('Features granted to this connection: mail.read.');
    expect(text).toContain('(the server is in read-only mode)');
    expect(text).toContain('+ mail_search (read, medium risk)');
    expect(text).toMatch(/- mail_send \(send, high risk\): switched off on this server \(READ_ONLY is on/);
    expect(text).toMatch(/- calendar_list_events \(read, medium risk\): this connection was not granted "calendar.read"/);
  });
});

describe('the checks before anything reaches Microsoft', () => {
  it('refuses a tool the connection was not granted', async () => {
    const { result, text, calls } = await run('m365_call_tool', { name: 'mail_send', arguments: { to: ['a@b.example'], subject: 's', body: 'b' } }, undefined, { features: ['mail.read'] });
    expect(result.isError).toBe(true);
    expect(text).toContain('needs the feature "mail.send"');
    expect(calls).toEqual([]);
    expect(audits().at(-1)).toMatchObject({ event: 'tool_call', tool: 'mail_send', risk: 'high', outcome: 'denied', reason: 'grant', user: ME.upn, endpoint: 'user' });
  });

  it('refuses a tool the operator switched off, even when the connection holds the feature', async () => {
    const { result, text, calls } = await run('mail_send', { to: ['a@b.example'], subject: 's', body: 'b' }, undefined, { features: ['mail.send'], config: { readOnly: true } });
    expect(result.isError).toBe(true);
    expect(text).toContain('switched off on this server');
    expect(calls).toEqual([]);
  });

  it('refuses the other endpoint\'s tools whatever the grant claims', async () => {
    const microsoft = fakeMicrosoft();
    const config = testConfig({ fetch: microsoft.fetch });
    // A user-endpoint grant that claims admin features, as a forged or confused client might.
    const grant = grantFor(config, 'user', ['users.read', 'users.execute', 'graph.read', 'mail.read']);
    for (const [name, args] of [['users_list', {}], ['users_reset_password', { user: 'bob@contoso.example' }], ['graph_get', { path: '/users' }]] as const) {
      const direct = await callTool(config, grant, name, args);
      expect(direct.isError, name).toBe(true);
      expect(textOf(direct)).toBe(`There is no tool called "${name}".`);
      const wrapped = await callTool(config, grant, 'm365_call_tool', { name, arguments: args });
      expect(wrapped.isError, name).toBe(true);
    }
    const admin = grantFor(config, 'admin');
    expect((await callTool(config, admin, 'mail_search', {})).isError).toBe(true);
    expect((await callTool(config, admin, 'm365_find_tools', {})).isError).toBe(true);
    expect(microsoft.calls).toEqual([]);
  });

  it('checks arguments against the schema first', async () => {
    for (const args of [{ query: 'x', nope: 1 }, { top: 'ten' }, { top: 5000 }, { after: 'yesterday' }]) {
      const { result, calls } = await run('mail_search', args);
      expect(result.isError, JSON.stringify(args)).toBe(true);
      expect(calls).toEqual([]);
    }
    expect(audits().at(-1)).toMatchObject({ outcome: 'invalid_arguments' });
  });

  it('keeps the call tool from being pointed at itself or fed loose arguments', async () => {
    expect((await run('m365_call_tool', { name: 'm365_call_tool', arguments: {} })).result.isError).toBe(true);
    expect((await run('m365_call_tool', { name: 'mail_search', query: 'x' })).text).toContain('Put the tool\'s arguments inside "arguments"');
    expect((await run('m365_call_tool', {})).result.isError).toBe(true);
    expect((await run('mail_search', [1, 2])).text).toBe('Tool arguments must be an object.');
  });

  it('never logs arguments, results or tokens', async () => {
    await run('mail_send', { to: ['victim@contoso.example'], subject: 'TOP-SECRET-SUBJECT', body: 'TOP-SECRET-BODY' });
    const logged = [...log.mock.calls, ...errors.mock.calls].map((call) => String(call[0])).join('\n');
    expect(logged).toContain('"outcome":"ok"');
    expect(logged).not.toContain('TOP-SECRET');
    expect(logged).not.toContain('victim@');
    expect(logged).not.toContain('token-user');
  });
});

describe('what Graph\'s refusals turn into', () => {
  it('names the missing permission on a 403 when the sign-in lacks it', async () => {
    const { result, text } = await run('mail_search', { query: 'x' }, () => graphFailure(403, 'ErrorAccessDenied', 'Access is denied.'), { scopes: ['User.Read'] });
    expect(result.isError).toBe(true);
    expect(text).toContain('HTTP 403 ErrorAccessDenied');
    expect(text).toContain('does not carry the Microsoft Graph permission Mail.Read');
  });

  it('says it is the account\'s own rights when the permission is there', async () => {
    const { text } = await run('users_list', {}, () => graphFailure(403, 'Authorization_RequestDenied'), { scopes: ['User.Read.All', 'Directory.Read.All'] });
    expect(text).toContain('refused this for the signed-in account');
    expect(text).toContain('This server cannot widen that');
  });

  it('explains expired sign-ins, bad ids and throttling', async () => {
    expect((await run('mail_search', {}, () => graphFailure(401, 'InvalidAuthenticationToken'))).text).toContain('sign in again');
    expect((await run('mail_get_message', { messageId: 'nope' }, () => graphFailure(404, 'ErrorItemNotFound'))).text).toContain('Check the ids');
    const busy = await run('mail_search', {}, () => Response.json({ error: { code: 'TooManyRequests', message: 'slow down' } }, { status: 429, headers: { 'Retry-After': '12' } }));
    expect(busy.text).toContain('Try again in 12 seconds');
  });

  it('hides the detail of an unexpected failure', async () => {
    const microsoft = fakeMicrosoft(() => new Response('<html>not json</html>', { headers: { 'Content-Type': 'application/json' } }));
    const config = testConfig({ fetch: microsoft.fetch });
    const result = await callTool(config, grantFor(config, 'user'), 'profile_get_me', {});
    // Either a clean answer or a clean error: never a stack trace or the raw body.
    expect(textOf(result)).not.toContain('<html>');
    expect(textOf(result)).not.toMatch(/at \w+ \(/);
  });
});

describe('mail', () => {
  it('"deleting" mail moves it to Deleted Items and reports the new ids', async () => {
    const { json, calls } = await run('mail_trash_messages', { messageIds: ['A/1', 'B=2'] }, (call) => ({ id: `moved-${call.path.split('/')[3]}` }));
    expect(calls.map((call) => `${call.method} ${call.path}`).sort()).toEqual(['POST /me/messages/A%2F1/move', 'POST /me/messages/B%3D2/move']);
    for (const call of calls) expect(call.body).toEqual({ destinationId: 'deleteditems' });
    expect(calls.some((call) => call.method === 'DELETE')).toBe(false);
    expect(json()).toMatchObject({ succeeded: 2, failed: 0, results: [{ id: 'A/1', ok: true, newId: 'moved-A%2F1' }, { id: 'B=2', ok: true }] });
  });

  it('reports each message on its own when one fails', async () => {
    const { json, result } = await run('mail_trash_messages', { messageIds: ['good', 'gone'] }, (call) => (call.path.includes('gone') ? graphFailure(404, 'ErrorItemNotFound', 'Not found.') : { id: 'new' }));
    expect(result.isError).toBeUndefined();
    expect(json()).toMatchObject({ succeeded: 1, failed: 1, results: [{ id: 'good', ok: true }, { id: 'gone', ok: false, error: 'HTTP 404 ErrorItemNotFound: Not found.' }] });
  });

  it('will not file mail into Deleted Items or Junk, by name or by id', async () => {
    for (const folder of ['deleteditems', 'Deleted Items', 'junkemail']) {
      const { result, calls, text } = await run('mail_update_messages', { messageIds: ['m1'], moveToFolder: folder });
      expect(result.isError, folder).toBe(true);
      expect(text).toContain('mail_trash_messages');
      expect(calls.filter((call) => call.method !== 'GET')).toEqual([]);
    }
    const byId = await run('mail_update_messages', { messageIds: ['m1'], moveToFolder: 'AAMkTrashId' }, (call) => (call.path === '/me/mailFolders/deleteditems' ? { id: 'AAMkTrashId' } : {}));
    expect(byId.result.isError).toBe(true);
    expect(byId.calls.filter((call) => call.method !== 'GET')).toEqual([]);
  });

  it('adds and removes categories without losing the ones already there', async () => {
    const { calls } = await run('mail_update_messages', { messageIds: ['m1'], addCategories: ['Finance'], removeCategories: ['old'], isRead: true }, (call) =>
      call.method === 'GET' ? { categories: ['Old', 'Keep', 'finance'] } : {},
    );
    const patch = calls.find((call) => call.method === 'PATCH')!;
    expect(patch.path).toBe('/me/messages/m1');
    expect(patch.body).toEqual({ categories: ['Keep', 'finance'], isRead: true });
  });

  it('sends plain text as text, and refuses active HTML rather than rewriting it', async () => {
    const sent = await run('mail_send', { to: ['bob@contoso.example'], cc: ['c@contoso.example'], subject: 'Hi', body: 'Line <b>one</b>' });
    expect(sent.calls).toHaveLength(1);
    expect(sent.calls[0]!.path).toBe('/me/sendMail');
    expect(sent.calls[0]!.body).toMatchObject({
      saveToSentItems: true,
      message: { subject: 'Hi', body: { contentType: 'text', content: 'Line <b>one</b>' }, toRecipients: [{ emailAddress: { address: 'bob@contoso.example' } }], ccRecipients: [{ emailAddress: { address: 'c@contoso.example' } }] },
    });
    for (const body of ['<p onclick="x()">hi</p>', '<img src="https://tracker.example/p.gif">', '<script>x</script>', '<a href="javascript:x">y</a>']) {
      const refused = await run('mail_send', { to: ['bob@contoso.example'], subject: 'Hi', body, bodyType: 'html' });
      expect(refused.result.isError, body).toBe(true);
      expect(refused.calls).toEqual([]);
    }
    expect((await run('mail_send', { to: ['not-an-address'], subject: 'Hi', body: 'x' })).result.isError).toBe(true);
  });
});

describe('teams', () => {
  const BOB = '00000000-bbbb-4000-8000-0000000000b0';

  it('turns @Name into a real mention, escaping the rest', async () => {
    const { calls, json } = await run(
      'teams_send_chat_message',
      { chatId: '19:abc@thread.v2', body: 'Hi @Bob <Ops>, 1 < 2\nthanks', mentions: [{ userId: BOB, name: 'Bob <Ops>' }] },
      () => ({ id: 'msg-1' }),
    );
    expect(calls[0]!.path).toBe('/chats/19%3Aabc%40thread.v2/messages');
    expect(calls[0]!.body).toEqual({
      body: { contentType: 'html', content: 'Hi <at id="0">Bob &lt;Ops&gt;</at>, 1 &lt; 2<br>thanks' },
      mentions: [{ id: 0, mentionText: 'Bob <Ops>', mentioned: { user: { id: BOB, displayName: 'Bob <Ops>', userIdentityType: 'aadUser' } } }],
    });
    expect(json()).toMatchObject({ ok: true, id: 'msg-1' });
    const loose = await run('teams_send_chat_message', { chatId: 'c1', body: 'hi', mentions: [{ userId: 'not-a-directory-id', name: 'Bob' }] });
    expect(loose.result.isError).toBe(true);
    expect(loose.calls).toEqual([]);
  });

  it('sends plain text untouched when nobody is mentioned', async () => {
    const { calls } = await run('teams_send_chat_message', { chatId: 'c1', body: 'a < b' }, () => ({ id: 'm' }));
    expect(calls[0]!.body).toEqual({ body: { contentType: 'text', content: 'a < b' } });
  });
});

describe('files', () => {
  it('addresses an item by path with every segment encoded', async () => {
    const { calls } = await run('files_list_children', { driveId: 'me', path: '/Reports/Q1 2026/a#b' }, () => ({ value: [] }));
    expect(new URL(calls[0]!.url).pathname).toBe('/v1.0/me/drive/root:/Reports/Q1%202026/a%23b:/children');
  });

  it('refuses a path that climbs out', async () => {
    for (const path of ['../../users', '/a/../b', '/a/./b']) {
      const { result, calls } = await run('files_list_children', { driveId: 'me', path });
      expect(result.isError, path).toBe(true);
      expect(calls).toEqual([]);
    }
  });

  it('lists the top of a drive by default, shaped small', async () => {
    const { calls, json } = await run('files_list_children', { driveId: 'b!drive' }, () => ({
      value: [{ id: '1', name: 'Docs', folder: { childCount: 3 }, parentReference: { driveId: 'b!drive', path: '/drives/b!drive/root:' }, lastModifiedDateTime: 't', '@odata.etag': 'x', cTag: 'y' }],
    }));
    expect(calls[0]!.path).toBe('/drives/b!drive/root/children');
    expect(json().value).toEqual([{ id: '1', name: 'Docs', kind: 'folder', childCount: 3, driveId: 'b!drive', parentPath: '/', modified: 't' }]);
  });

  it('starts an upload session in the folder, refusing a name that is taken unless told otherwise', async () => {
    const uploadUrl = 'https://contoso.sharepoint.com/sites/web/_api/v2.0/drives/b!lib/items/01F/uploadSession?guid=abc&tempauth=secret-bearer';
    const { calls, json } = await run('files_create_upload_session', { driveId: 'b!lib', parentItemId: '01FOLDER', filename: 'Home page.html' }, () => ({
      '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#microsoft.graph.uploadSession',
      uploadUrl,
      expirationDateTime: '2026-12-13T10:00:00Z',
      nextExpectedRanges: ['0-'],
    }));
    expect(calls.map((call) => `${call.method} ${new URL(call.url).pathname}`)).toEqual(['POST /v1.0/drives/b!lib/items/01FOLDER:/Home%20page.html:/createUploadSession']);
    expect(calls[0]!.body).toEqual({ item: { '@microsoft.graph.conflictBehavior': 'fail' } });
    expect(json()).toMatchObject({ uploadUrl, expirationDateTime: '2026-12-13T10:00:00Z' });
    expect(json().howToUpload).toContain('Content-Range: bytes 0-$((n-1))/$n');
    expect(json().howToUpload).toContain('no Authorization header');
  });

  it('starts an upload session at the top of the drive, with the conflict behaviour asked for', async () => {
    const { calls } = await run('files_create_upload_session', { driveId: 'me', filename: 'logo.png', ifExists: 'replace' }, () => ({ uploadUrl: 'https://contoso-my.sharepoint.com/upload?x=1' }));
    expect(new URL(calls[0]!.url).pathname).toBe('/v1.0/me/drive/root:/logo.png:/createUploadSession');
    expect(calls[0]!.body).toEqual({ item: { '@microsoft.graph.conflictBehavior': 'replace' } });
  });

  it('never logs the upload address, which works without a token', async () => {
    const uploadUrl = 'https://contoso.sharepoint.com/upload?tempauth=do-not-log-me';
    const { result } = await run('files_create_upload_session', { driveId: 'me', filename: 'a.bin' }, () => ({ uploadUrl }));
    expect(result.isError).toBeFalsy();
    const logged = [...log.mock.calls, ...errors.mock.calls].map((call: unknown[]) => String(call[0])).join('\n');
    expect(logged).toContain('files_create_upload_session');
    expect(logged).not.toContain('do-not-log-me');
  });

  it('says so when Graph hands back no upload address', async () => {
    const { result, text } = await run('files_create_upload_session', { driveId: 'me', filename: 'a.bin' }, () => ({}));
    expect(result.isError).toBe(true);
    expect(text).toContain('did not return an upload address');
  });

  it('composes a file from text and stored files, reading each file once', async () => {
    const theme = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode('<style>b{}</style>')]);
    const { calls, json } = await run(
      'files_compose',
      {
        driveId: 'b!site',
        parentItemId: '01PAGES',
        filename: 'about.html',
        parts: [{ text: '<head>' }, { driveId: 'b!shared', itemId: '01THEME' }, { text: '</head><p>Hé</p>' }, { driveId: 'b!shared', itemId: '01THEME' }],
      },
      (call) => {
        if (call.path === '/drives/b!shared/items/01THEME') return { id: '01THEME', name: 'theme.html', size: theme.length, file: { mimeType: 'text/html' } };
        if (call.path === '/drives/b!shared/items/01THEME/content') return new Response(theme);
        return { id: '01NEW', name: 'about.html', size: 99, file: {}, parentReference: { driveId: 'b!site' } };
      },
    );
    expect(calls.map((call) => `${call.method} ${new URL(call.url).pathname}`)).toEqual([
      'GET /v1.0/drives/b!shared/items/01THEME',
      'GET /v1.0/drives/b!shared/items/01THEME/content',
      'PUT /v1.0/drives/b!site/items/01PAGES:/about.html:/content',
    ]);
    const put = calls[2]!;
    expect(put.query.get('@microsoft.graph.conflictBehavior')).toBe('fail');
    expect(put.headers.get('content-type')).toBe('application/octet-stream');
    // The byte order mark is dropped where the theme lands mid-file, and text goes out as UTF-8.
    expect(new TextDecoder().decode(put.body)).toBe('<head><style>b{}</style></head><p>Hé</p><style>b{}</style>');
    expect(json()).toMatchObject({ ok: true, id: '01NEW', name: 'about.html' });
  });

  it('keeps a byte order mark at the very start of a composed file', async () => {
    const { calls } = await run('files_compose', { driveId: 'me', filename: 'a.txt', parts: [{ driveId: 'me', path: 'Shared/head.txt' }, { text: 'x' }] }, (call) => {
      if (call.method === 'GET' && call.path.endsWith('/content')) return new Response(new Uint8Array([0xef, 0xbb, 0xbf, 0x41]));
      if (call.method === 'GET') return { name: 'head.txt', size: 4, file: {} };
      return { id: 'n' };
    });
    expect(new URL(calls[0]!.url).pathname).toBe('/v1.0/me/drive/root:/Shared/head.txt:');
    expect([...calls.at(-1)!.body]).toEqual([0xef, 0xbb, 0xbf, 0x41, 0x78]);
  });

  it('refuses parts that are neither text nor a file, before calling Graph', async () => {
    for (const part of [{ text: 'a', driveId: 'me', itemId: 'x' }, { driveId: 'me' }, { itemId: 'x' }, {}, { driveId: 'me', itemId: 'x', path: 'a' }]) {
      const { result, calls } = await run('files_compose', { driveId: 'me', filename: 'a.txt', parts: [part] });
      expect(result.isError, JSON.stringify(part)).toBe(true);
      expect(calls).toEqual([]);
    }
    const { result, calls } = await run('files_compose', {
      driveId: 'me',
      filename: 'a.txt',
      parts: Array.from({ length: 11 }, (_, index) => ({ driveId: 'me', itemId: `f${index}` })),
    });
    expect(textOf(result)).toContain('at most 10 different files');
    expect(calls).toEqual([]);
  });

  it('writes nothing when a part is a folder or the result would be too large', async () => {
    const folder = await run('files_compose', { driveId: 'me', filename: 'a.txt', parts: [{ driveId: 'me', itemId: 'F' }] }, () => ({ name: 'Docs', folder: { childCount: 2 } }));
    expect(folder.text).toContain('"Docs" is a folder, not a file');
    expect(folder.calls.map((call) => call.method)).toEqual(['GET']);
    const large = await run('files_compose', { driveId: 'me', filename: 'a.txt', parts: [{ text: 'x' }, { driveId: 'me', itemId: 'big' }] }, () => ({ name: 'big.bin', size: 4 * 1024 * 1024, file: {} }));
    expect(large.text).toContain('larger than 4 MB');
    expect(large.calls.map((call) => call.path)).toEqual(['/me/drive/items/big']);
  });

  it('shows a file\'s quickXorHash, to check an upload against', async () => {
    const { json } = await run('files_get_item', { driveId: 'me', itemId: '01A' }, () => ({ id: '01A', name: 'a.bin', size: 3, file: { mimeType: 'application/octet-stream', hashes: { quickXorHash: 'AQAAAAAAAAAAAAAAAwAAAAAAAAA=' } } }));
    expect(json()).toMatchObject({ id: '01A', size: 3, quickXorHash: 'AQAAAAAAAAAAAAAAAwAAAAAAAAA=' });
  });

  it('deletes to the recycle bin with a plain DELETE on the item', async () => {
    const { calls } = await run('files_delete', { driveId: 'me', itemId: '01ABC' }, () => undefined);
    expect(calls.map((call) => `${call.method} ${call.path}`)).toEqual(['DELETE /me/drive/items/01ABC']);
    expect(calls[0]!.path).not.toContain('permanentDelete');
  });
});

describe('admin tools', () => {
  it('builds the sign-in log filter from plain arguments, escaping quotes', async () => {
    const { calls } = await run('audit_list_sign_ins', { user: "O'Brien@Contoso.example", outcome: 'failure', after: '2026-03-01', ipAddress: '203.0.113.7' }, () => ({ value: [] }));
    expect(calls[0]!.path).toBe('/auditLogs/signIns');
    expect(calls[0]!.query.get('$filter')).toBe(
      "(userPrincipalName eq 'o''brien@contoso.example') and (status/errorCode ne 0) and (ipAddress eq '203.0.113.7') and (createdDateTime ge 2026-03-01T00:00:00Z)",
    );
    expect(calls[0]!.query.get('$orderby')).toBe('createdDateTime desc');
    expect(calls[0]!.query.get('$top')).toBe('25');
  });

  it('resets a password to a generated one that must be changed, and returns it once', async () => {
    const { calls, json } = await run('users_reset_password', { user: 'bob@contoso.example' }, () => undefined);
    expect(calls).toHaveLength(1);
    expect(calls[0]!.method).toBe('PATCH');
    expect(calls[0]!.path).toBe('/users/bob%40contoso.example');
    const sent = calls[0]!.body.passwordProfile;
    expect(sent.forceChangePasswordNextSignIn).toBe(true);
    expect(sent.password).toMatch(/^.{20}$/);
    for (const pattern of [/[a-z]/, /[A-Z]/, /[0-9]/, /[^A-Za-z0-9]/]) expect(sent.password).toMatch(pattern);
    expect(json().temporaryPassword).toBe(sent.password);
    const again = await run('users_reset_password', { user: 'bob@contoso.example' }, () => undefined);
    expect(again.calls[0]!.body.passwordProfile.password).not.toBe(sent.password);
    // The password reaches the caller, never the log.
    expect(JSON.stringify(log.mock.calls)).not.toContain(sent.password);
  });

  it('will not delete the account that is signed in', async () => {
    for (const user of [ME.id, ME.upn.toUpperCase()]) {
      const { result, calls } = await run('users_delete', { user });
      expect(result.isError).toBe(true);
      expect(calls).toEqual([]);
    }
    const other = await run('users_delete', { user: 'bob@contoso.example' }, () => undefined);
    expect(other.calls.map((call) => `${call.method} ${call.path}`)).toEqual(['DELETE /users/bob%40contoso.example']);
  });

  it('wipes a device only when the caller names it correctly', async () => {
    const route = (call: Call) => (call.method === 'GET' ? { id: 'dev-1', deviceName: 'LAPTOP-042' } : undefined);
    const wrong = await run('intune_wipe_device', { managedDevice: 'dev-1', confirmDeviceName: 'LAPTOP-024' }, route);
    expect(wrong.result.isError).toBe(true);
    expect(wrong.text).toContain('that device is called "LAPTOP-042". Nothing was done.');
    expect(wrong.calls.filter((call) => call.method !== 'GET')).toEqual([]);
    expect((await run('intune_wipe_device', { managedDevice: 'dev-1' }, route)).result.isError).toBe(true);
    const right = await run('intune_wipe_device', { managedDevice: 'dev-1', confirmDeviceName: 'LAPTOP-042' }, route);
    expect(right.calls.map((call) => `${call.method} ${call.path}`)).toEqual(['GET /deviceManagement/managedDevices/dev-1', 'POST /deviceManagement/managedDevices/dev-1/wipe']);
    expect(right.calls[1]!.body).toEqual({ keepEnrollmentData: false, keepUserData: false });
  });

  it('keeps the generic Graph tool to reading, on Graph, on the path given', async () => {
    for (const path of ['/users?$top=1', '/users/../me', '/./users', 'users', '/users/%2e%2e/x', '/$batch', '/users#x', '/a b', 'https://evil.example/x', '//evil.example/x']) {
      const { result, calls } = await run('graph_get', { path });
      expect(result.isError, path).toBe(true);
      expect(calls, path).toEqual([]);
    }
    const { calls, json } = await run('graph_get', { path: '/identity/conditionalAccess/namedLocations', select: 'id,displayName', count: true, apiVersion: 'beta', top: 5 }, () => ({
      '@odata.context': 'c',
      '@odata.count': 7,
      '@odata.nextLink': 'https://graph.microsoft.com/beta/identity/conditionalAccess/namedLocations?$skiptoken=abc',
      value: [{ id: '1', displayName: 'HQ', '@odata.etag': 'e' }],
    }));
    expect(calls).toHaveLength(1);
    expect(calls[0]!.method).toBe('GET');
    expect(calls[0]!.version).toBe('beta');
    expect(calls[0]!.headers.get('ConsistencyLevel')).toBe('eventual');
    expect(Object.fromEntries(calls[0]!.query)).toEqual({ $select: 'id,displayName', $top: '5', $count: 'true' });
    expect(json()).toEqual({ value: [{ id: '1', displayName: 'HQ' }], count: 7, nextCursor: '$skiptoken=abc' });
    expect(Object.keys(TOOLS.find((tool) => tool.name === 'graph_get')!.input)).not.toContain('method');
  });
});

describe('response size', () => {
  it('cuts a large answer at an item boundary and says so', async () => {
    const big = { value: Array.from({ length: 400 }, (_, index) => ({ id: `id-${index}`, subject: 'x'.repeat(200), receivedDateTime: 't' })) };
    const { text, json } = await run('mail_search', { top: 50 }, () => big, { config: { maxResponseChars: 4000 } });
    expect(text.length).toBeLessThan(4600);
    expect(json().value.length).toBeLessThan(400);
    expect(text).toMatch(/showing the first \d+/);
  });
});

it('gives both endpoints distinct names for their own tools', () => {
  const user = Object.values(metaNames('user'));
  const admin = Object.values(metaNames('admin'));
  expect(new Set([...user, ...admin]).size).toBe(8);
  for (const name of [...user, ...admin]) expect(TOOLS.some((tool) => tool.name === name)).toBe(false);
});
