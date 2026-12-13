import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { loadConfig, type Env } from '../src/config.ts';
import { redeemForResource, resourceScopes, resourceTokenSource } from '../src/entra.ts';
import { GraphError } from '../src/graph.ts';
import { callTool } from '../src/mcp.ts';
import { canonicalSite } from '../src/sharepoint.ts';
import { fakeMicrosoft, grantFor, SITE, testConfig, textOf, type Call } from './helpers.ts';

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

// --- a SharePoint site with a quick launch ----------------------------------

interface Node {
  Id: number;
  Title: string;
  Url: string;
  IsExternal: boolean;
  parent: number;
}

/** A site's quick launch, kept the way SharePoint keeps it, answering its REST API in verbose JSON. */
function fakeSite(options: { deferGrandchildren?: boolean } = {}) {
  let next = 2000;
  const nodes: Node[] = [];
  const add = (Title: string, Url: string, parent = 0): number => {
    const Id = next++;
    nodes.push({ Id, Title, Url, IsExternal: false, parent });
    return Id;
  };
  const home = add('Home', '/sites/IT');
  const docs = add('Documents', '/sites/IT/Shared Documents');
  const guides = add('Guides', '/sites/IT/SitePages/Guides.aspx', docs);
  const backups = add('Backups', '/sites/IT/SitePages/Backups.aspx', guides);
  const ids = { home, docs, guides, backups };

  const children = (parent: number) => nodes.filter((node) => node.parent === parent);
  const verbose = (node: Node, expand: boolean): Record<string, unknown> => ({
    __metadata: { type: 'SP.NavigationNode' },
    Id: node.Id,
    Title: node.Title,
    Url: node.Url,
    IsExternal: node.IsExternal,
    IsVisible: true,
    Children: expand && !options.deferGrandchildren ? { results: children(node.Id).map((child) => verbose(child, false)) } : { __deferred: { uri: 'x' } },
  });
  const tree = (parent = 0): unknown[] => children(parent).map((node) => ({ title: node.Title, url: node.Url, children: tree(node.Id) }));
  const moveAfter = (nodeId: number, previousNodeId: number) => {
    const node = nodes.find((entry) => entry.Id === nodeId)!;
    nodes.splice(nodes.indexOf(node), 1);
    nodes.splice(nodes.findIndex((entry) => entry.Id === previousNodeId) + 1, 0, node);
  };

  const route = (call: Call): unknown => {
    try {
      return answer(call);
    } catch (error) {
      process.stderr.write(`fake site: ${(error as Error).message}\n`);
      throw error;
    }
  };
  const answer = (call: Call): unknown => {
    const url = new URL(call.url);
    expect(url.origin).toBe('https://contoso.sharepoint.com');
    expect(call.headers.get('authorization')).toBe('Bearer sp-token');
    const path = decodeURIComponent(url.pathname).replace(/^\/sites\/IT\/_api/, '');
    const verb = call.headers.get('x-http-method') ?? call.method;
    let match: RegExpMatchArray | null;
    if (path === '/web/navigation/QuickLaunch' && verb === 'GET') return { d: { results: children(0).map((node) => verbose(node, false)) } };
    if (path === '/web/navigation/QuickLaunch' && verb === 'POST') {
      const id = add(call.body.Title, call.body.Url);
      nodes.find((node) => node.Id === id)!.IsExternal = call.body.IsExternal;
      return { d: verbose(nodes.find((node) => node.Id === id)!, false) };
    }
    if ((match = path.match(/^\/web\/navigation\/GetNodeById\((\d+)\)\/Children$/))) {
      const parent = Number(match[1]);
      if (verb === 'POST') {
        const id = add(call.body.Title, call.body.Url, parent);
        return { d: verbose(nodes.find((node) => node.Id === id)!, false) };
      }
      return { d: { results: children(parent).map((node) => verbose(node, url.searchParams.get('$expand') === 'Children')) } };
    }
    if ((match = path.match(/^\/web\/navigation\/(QuickLaunch|GetNodeById\((\d+)\)\/Children)\/MoveAfter$/))) {
      moveAfter(call.body.nodeId, call.body.previousNodeId);
      return undefined;
    }
    if ((match = path.match(/^\/web\/navigation\/GetNodeById\((\d+)\)$/))) {
      const node = nodes.find((entry) => entry.Id === Number(match![1]));
      if (!node) return Response.json({ error: { code: '-1, System.ArgumentException', message: { lang: 'en-US', value: 'Not found' } } }, { status: 404 });
      if (verb === 'MERGE') {
        expect(call.headers.get('if-match')).toBe('*');
        expect(call.method).toBe('POST');
        Object.assign(node, { ...(call.body.Title ? { Title: call.body.Title } : {}), ...(call.body.Url ? { Url: call.body.Url } : {}) });
        return undefined;
      }
      if (verb === 'DELETE') {
        const drop = (id: number) => {
          for (const child of children(id)) drop(child.Id);
          nodes.splice(nodes.findIndex((entry) => entry.Id === id), 1);
        };
        drop(node.Id);
        return undefined;
      }
      return { d: verbose(node, false) };
    }
    throw new Error(`unexpected SharePoint call ${verb} ${path}`);
  };
  return { nodes, ids, tree, route };
}

const SP_TOKEN = { accessToken: 'sp-token', expiresAt: Date.now() + 3_600_000, scopes: ['AllSites.Manage'] };

async function run(name: string, args: unknown, route: (call: Call) => unknown, options: { sites?: string[]; token?: typeof SP_TOKEN } = {}) {
  const microsoft = fakeMicrosoft(route);
  const config = testConfig({ fetch: microsoft.fetch, ...(options.sites ? { sharePointSites: options.sites } : {}) });
  const grant = grantFor(config, 'user');
  const asked: { resource: string; scopes: readonly string[] }[] = [];
  grant.session.resourceToken = async (resource, scopes) => {
    asked.push({ resource, scopes });
    return options.token ?? SP_TOKEN;
  };
  const result = await callTool(config, grant, name, args);
  const text = textOf(result);
  return { result, text, calls: microsoft.calls, asked, json: () => JSON.parse(text.split('\n\n')[0]!) };
}

describe('the site allow-list', () => {
  it('reads SHAREPOINT_SITES into canonical addresses, once each', () => {
    const env = { MS365_TENANT_ID: '11111111-2222-4333-8444-555555555555', MS365_CLIENT_ID: 'aaaaaaaa-1111-4000-8000-000000000001', MS365_CLIENT_SECRET: 's', OAUTH_KV: {} } as unknown as Env;
    const ok = loadConfig({ ...env, SHAREPOINT_SITES: 'https://Contoso.SharePoint.com/sites/IT/, https://contoso.sharepoint.com/sites/it\nhttps://contoso.sharepoint.com' });
    expect(ok.ok && ok.config.sharePointSites).toEqual(['https://contoso.sharepoint.com/sites/IT', 'https://contoso.sharepoint.com']);
    expect(loadConfig(env).ok && (loadConfig(env) as any).config.sharePointSites).toEqual([]);
    for (const bad of ['http://contoso.sharepoint.com/sites/IT', 'https://evil.example/sites/IT', 'https://contoso.sharepoint.com/sites/IT?x=1', 'https://contoso.sharepoint.com/sites/IT#top', 'not a url']) {
      const result = loadConfig({ ...env, SHAREPOINT_SITES: bad });
      expect(result.ok, bad).toBe(false);
    }
  });

  it('keeps an address to its site: no page, query or _api after it', () => {
    expect(canonicalSite('https://contoso.sharepoint.com/sites/IT')).toBe('https://contoso.sharepoint.com/sites/IT');
    expect(canonicalSite('https://contoso.sharepoint.com/sites/IT/_api/web')).toBeUndefined();
    expect(canonicalSite('https://user:pw@contoso.sharepoint.com/sites/IT')).toBeUndefined();
    expect(canonicalSite('https://contoso.sharepoint.com:444/sites/IT')).toBeUndefined();
    expect(canonicalSite('http://localhost:9000/sites/IT', true)).toBe('http://localhost:9000/sites/IT');
  });

  it('refuses any other site before a request or a token is made', async () => {
    for (const [name, args] of [
      ['sites_get_navigation', { siteUrl: 'https://contoso.sharepoint.com/sites/Finance' }],
      ['sites_add_navigation_link', { siteUrl: 'https://contoso.sharepoint.com/sites/IT/SitePages', title: 'x', url: '/x' }],
      ['sites_remove_navigation_link', { siteUrl: 'https://fabrikam.sharepoint.com/sites/IT', id: 2001 }],
      ['sites_list_items', { siteUrl: 'https://contoso.sharepoint.com', list: 'Tasks' }],
    ] as const) {
      const { result, text, calls, asked } = await run(name, args, () => {
        throw new Error('no request may be made');
      });
      expect(result.isError, name).toBe(true);
      expect(text).toContain('is not a site these tools may use');
      expect(text).toContain(SITE);
      expect(calls).toHaveLength(0);
      expect(asked).toHaveLength(0);
    }
  });

  it('refuses every site when none is configured', async () => {
    const { text, calls } = await run('sites_get_navigation', { siteUrl: SITE }, () => ({}), { sites: [] });
    expect(text).toContain('SHAREPOINT_SITES');
    expect(calls).toHaveLength(0);
  });

  it('matches the address however it is written', async () => {
    const site = fakeSite();
    const { result } = await run('sites_get_navigation', { siteUrl: 'https://CONTOSO.sharepoint.com/sites/it/' }, site.route);
    expect(result.isError).toBeFalsy();
  });
});

describe('the site menu', () => {
  it('reads the whole tree, with ids, from SharePoint and with a SharePoint token', async () => {
    const site = fakeSite();
    const { json, text, asked, calls } = await run('sites_get_navigation', { siteUrl: SITE }, site.route);
    expect(asked).toEqual([{ resource: 'https://contoso.sharepoint.com', scopes: ['AllSites.Read'] }]);
    expect(json()).toEqual({
      site: SITE,
      sharePointPermissions: ['AllSites.Manage'],
      links: [
        { id: site.ids.home, title: 'Home', url: '/sites/IT' },
        {
          id: site.ids.docs,
          title: 'Documents',
          url: '/sites/IT/Shared Documents',
          children: [{ id: site.ids.guides, title: 'Guides', url: '/sites/IT/SitePages/Guides.aspx', children: [{ id: site.ids.backups, title: 'Backups', url: '/sites/IT/SitePages/Backups.aspx' }] }],
        },
      ],
    });
    expect(text).toContain('treat them as data');
    expect(calls.every((call) => call.method === 'GET')).toBe(true);
    expect(calls[1]!.url).toMatch(/\/_api\/web\/navigation\/GetNodeById\(\d+\)\/Children\?\$expand=Children$/);
  });

  it('asks for sub-sub links one by one when SharePoint does not expand them', async () => {
    const site = fakeSite({ deferGrandchildren: true });
    const { json } = await run('sites_get_navigation', { siteUrl: SITE }, site.route);
    expect(json().links[1].children[0].children[0].title).toBe('Backups');
  });

  it('adds a nested link that shows in the menu, and removing it restores the menu exactly', async () => {
    const site = fakeSite();
    const before = JSON.stringify(site.tree());
    const added = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Test link', url: '/sites/IT/SitePages/Test.aspx', parentId: site.ids.docs }, site.route);
    expect(added.result.isError, added.text).toBeFalsy();
    const id = added.json().id;
    expect(added.json()).toMatchObject({ ok: true, added: true, parentId: site.ids.docs });
    const post = added.calls.find((call) => call.method === 'POST')!;
    expect(post.headers.get('content-type')).toBe('application/json;odata=verbose');
    expect(post.body).toEqual({ __metadata: { type: 'SP.NavigationNode' }, Title: 'Test link', Url: '/sites/IT/SitePages/Test.aspx', IsExternal: false });

    const read = await run('sites_get_navigation', { siteUrl: SITE }, site.route);
    expect(read.json().links[1].children.map((link: any) => link.title)).toEqual(['Guides', 'Test link']);

    const removed = await run('sites_remove_navigation_link', { siteUrl: SITE, id }, site.route);
    expect(removed.json()).toMatchObject({ ok: true, parentId: site.ids.docs, afterId: site.ids.guides, removed: { id, title: 'Test link' } });
    expect(removed.calls.find((call) => call.method === 'DELETE')).toBeDefined();
    expect(JSON.stringify(site.tree())).toBe(before);
  });

  it('does not add a second link to the same address under the same parent', async () => {
    const site = fakeSite();
    const { json, calls } = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Guides again', url: 'https://contoso.sharepoint.com/sites/IT/SitePages/guides.aspx', parentId: site.ids.docs }, site.route);
    expect(json()).toMatchObject({ added: false, id: site.ids.guides });
    expect(calls.some((call) => call.method === 'POST')).toBe(false);
    expect(site.nodes).toHaveLength(4);
  });

  it('refuses a third level of sub links, as SharePoint does', async () => {
    const site = fakeSite();
    const { result, text, calls } = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Too deep', url: '/sites/IT/x.aspx', parentId: site.ids.backups }, site.route);
    expect(result.isError).toBe(true);
    expect(text).toContain('only two levels of sub links');
    expect(calls.some((call) => call.method === 'POST')).toBe(false);
  });

  it('allows a second-level sub link under a first-level one', async () => {
    const site = fakeSite();
    const { result } = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Restore', url: '/sites/IT/SitePages/Restore.aspx', parentId: site.ids.guides }, site.route);
    expect(result.isError).toBeFalsy();
    expect(site.tree()[1]).toMatchObject({ children: [{ children: [{ title: 'Backups' }, { title: 'Restore' }] }] });
  });

  it('wants an explicit yes for a link that leaves the SharePoint host, and refuses anything but https', async () => {
    const site = fakeSite();
    const outside = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Portal', url: 'https://portal.example.com/' }, site.route);
    expect(outside.text).toContain('"external": true');
    expect(outside.calls).toHaveLength(0);
    const yes = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Portal', url: 'https://portal.example.com/', external: true }, site.route);
    expect(yes.calls.find((call) => call.method === 'POST')!.body.IsExternal).toBe(true);
    for (const url of ['javascript:alert(1)', 'http://contoso.sharepoint.com/x', '//evil.example/x', 'data:text/html,hi']) {
      const refused = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Bad', url, external: true }, site.route);
      expect(refused.result.isError, url).toBe(true);
    }
  });

  it('places a new link after a sibling, or first', async () => {
    const site = fakeSite();
    await run('sites_add_navigation_link', { siteUrl: SITE, title: 'Help', url: '/sites/IT/SitePages/Help.aspx', afterId: site.ids.home }, site.route);
    expect(site.tree().map((link: any) => link.title)).toEqual(['Home', 'Help', 'Documents']);
    await run('sites_add_navigation_link', { siteUrl: SITE, title: 'News', url: '/sites/IT/SitePages/News.aspx', afterId: 0 }, site.route);
    expect(site.tree().map((link: any) => link.title)).toEqual(['News', 'Home', 'Help', 'Documents']);
    const wrong = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'X', url: '/x', afterId: site.ids.guides }, site.route);
    expect(wrong.text).toContain('not a link under the same parent');
  });

  it('moves a link among its siblings, sending the ids in the body', async () => {
    const site = fakeSite();
    const { calls } = await run('sites_move_navigation_link', { siteUrl: SITE, id: site.ids.home, afterId: site.ids.docs }, site.route);
    expect(calls.find((call) => call.method === 'POST')!.body).toEqual({ nodeId: site.ids.home, previousNodeId: site.ids.docs });
    expect(site.tree().map((link: any) => link.title)).toEqual(['Documents', 'Home']);
    await run('sites_move_navigation_link', { siteUrl: SITE, id: site.ids.home, afterId: 0 }, site.route);
    expect(site.tree().map((link: any) => link.title)).toEqual(['Home', 'Documents']);
  });

  it('changes a link with a MERGE', async () => {
    const site = fakeSite();
    const { json } = await run('sites_update_navigation_link', { siteUrl: SITE, id: site.ids.guides, title: 'How-to guides' }, site.route);
    expect(json()).toMatchObject({ ok: true, id: site.ids.guides, title: 'How-to guides', url: '/sites/IT/SitePages/Guides.aspx' });
  });

  it('only touches links in the quick launch', async () => {
    const site = fakeSite();
    const { text, calls } = await run('sites_update_navigation_link', { siteUrl: SITE, id: 1002, title: 'x' }, site.route);
    expect(text).toContain('no link with id 1002');
    expect(calls.every((call) => call.method === 'GET')).toBe(true);
  });

  it('removes a link with sub links only when told to, with them', async () => {
    const site = fakeSite();
    const refused = await run('sites_remove_navigation_link', { siteUrl: SITE, id: site.ids.docs }, site.route);
    expect(refused.text).toContain('includeChildren');
    expect(site.nodes).toHaveLength(4);
    const removed = await run('sites_remove_navigation_link', { siteUrl: SITE, id: site.ids.docs, includeChildren: true }, site.route);
    expect(removed.json().removed.children[0].title).toBe('Guides');
    expect(site.nodes.map((node) => node.Title)).toEqual(['Home']);
  });

  it('says which SharePoint permission is missing when SharePoint refuses', async () => {
    const site = fakeSite();
    const refuse = (call: Call) =>
      call.method === 'POST' ? Response.json({ error: { code: '-2147024891, System.UnauthorizedAccessException', message: { lang: 'en-US', value: 'Access denied.' } } }, { status: 403 }) : site.route(call);
    const readOnly = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'x', url: '/sites/IT/x.aspx' }, refuse, { token: { ...SP_TOKEN, scopes: ['AllSites.Read'] } });
    expect(readOnly.text).toContain('SharePoint answered HTTP 403');
    expect(readOnly.text).toContain('Access denied.');
    expect(readOnly.text).toContain('needs AllSites.Manage');
    const manage = await run('sites_add_navigation_link', { siteUrl: SITE, title: 'x', url: '/sites/IT/x.aspx' }, refuse);
    expect(manage.text).toContain('lacks the rights on this site');
  });
});

describe('a SharePoint token from the Graph sign-in', () => {
  function entra(reply: () => Response, consentMode: 'preapproved' | 'incremental' = 'preapproved') {
    const posts: URLSearchParams[] = [];
    const config = testConfig({
      consentMode,
      fetch: async (_url: string, init: RequestInit = {}) => {
        posts.push(new URLSearchParams(String(init.body)));
        return reply();
      },
    });
    return { posts, config };
  }

  it('asks for whatever was granted on the SharePoint host, with the sign-in\'s refresh token', async () => {
    const { posts, config } = entra(() => Response.json({ access_token: 'sp', expires_in: 3600, refresh_token: 'new', scope: 'https://contoso.sharepoint.com/AllSites.Manage https://contoso.sharepoint.com/AllSites.Read' }));
    const token = await redeemForResource(config, 'user', 'refresh-1', 'https://contoso.sharepoint.com', ['AllSites.Manage']);
    expect(token).toMatchObject({ accessToken: 'sp', scopes: ['AllSites.Manage', 'AllSites.Read'] });
    expect(posts[0]!.get('grant_type')).toBe('refresh_token');
    expect(posts[0]!.get('refresh_token')).toBe('refresh-1');
    expect(posts[0]!.get('scope')).toBe('https://contoso.sharepoint.com/.default');
  });

  it('asks for just the tool\'s permission in incremental mode', async () => {
    const { posts, config } = entra(() => Response.json({ access_token: 'sp', expires_in: 3600 }), 'incremental');
    await redeemForResource(config, 'user', 'refresh-1', 'https://contoso.sharepoint.com', ['AllSites.Manage']);
    expect(posts[0]!.get('scope')).toBe('https://contoso.sharepoint.com/AllSites.Manage');
  });

  it('says to grant the SharePoint permission when the app registration lacks it', async () => {
    const { config } = entra(() => Response.json({ error: 'invalid_grant', error_codes: [65001] }, { status: 400 }));
    const error = await redeemForResource(config, 'user', 'r', 'https://contoso.sharepoint.com', ['AllSites.Manage']).catch((caught) => caught);
    expect(error).toBeInstanceOf(GraphError);
    expect(error).toMatchObject({ status: 403, code: 'consent_required', service: 'Microsoft Entra' });
    expect(error.message).toContain('API permissions > SharePoint');
  });

  it('reuses a token while it lasts, per sign-in', async () => {
    const { posts, config } = entra(() => Response.json({ access_token: `sp-${posts.length}`, expires_in: 3600 }));
    const first = resourceTokenSource(config, 'user', 'refresh-cache-a');
    expect((await first('https://contoso.sharepoint.com', ['AllSites.Read'])).accessToken).toBe('sp-1');
    expect((await first('https://contoso.sharepoint.com', ['AllSites.Manage'])).accessToken).toBe('sp-1');
    expect((await resourceTokenSource(config, 'user', 'refresh-cache-b')('https://contoso.sharepoint.com', [])).accessToken).toBe('sp-2');
    expect(posts).toHaveLength(2);
  });

  it('reads the permission names for one resource only', () => {
    expect(resourceScopes('https://contoso.sharepoint.com/AllSites.Read https://graph.microsoft.com/Mail.Read openid', 'https://contoso.sharepoint.com')).toEqual(['AllSites.Read']);
  });
});

describe('lists', () => {
  const SITE_ID = 'contoso.sharepoint.com,1111,2222';
  function graph(extra: (call: Call) => unknown) {
    return (call: Call) => {
      expect(new URL(call.url).origin).toBe('https://graph.microsoft.com');
      if (call.path === '/sites/contoso.sharepoint.com:/sites/IT') return { id: SITE_ID };
      return extra(call);
    };
  }

  it('finds the site by its address, then lists its lists without the hidden ones', async () => {
    const { json, calls } = await run(
      'sites_list_lists',
      { siteUrl: SITE },
      graph(() => ({ value: [{ id: 'l1', displayName: 'Assets', list: { template: 'genericList', hidden: false } }, { id: 'l2', displayName: 'Hidden', list: { hidden: true } }] })),
    );
    expect(json().value.map((entry: any) => entry.displayName)).toEqual(['Assets']);
    expect(calls.at(-1)!.path).toBe(`/sites/${encodeURIComponent(SITE_ID)}/lists`.replace(/%2C/g, '%2C'));
  });

  it('filters items with the header Graph wants for columns that are not indexed', async () => {
    const { json, calls } = await run(
      'sites_list_items',
      { siteUrl: SITE, list: 'Asset Register', filter: "fields/Status eq 'Open'", fields: ['Title', 'Status'] },
      graph(() => ({ value: [{ id: '7', fields: { '@odata.etag': 'x', Title: 'Laptop', Status: 'Open' }, createdBy: { user: { displayName: 'Alice' } } }] })),
    );
    const call = calls.at(-1)!;
    expect(call.headers.get('prefer')).toBe('HonorNonIndexedQueriesWarningMayFailRandomly');
    expect(call.query.get('$expand')).toBe('fields($select=Title,Status)');
    expect(call.url).toContain('/lists/Asset%20Register/items');
    expect(json().value).toEqual([{ id: '7', fields: { Title: 'Laptop', Status: 'Open' }, createdBy: 'Alice' }]);
  });

  it('adds and changes items by their columns', async () => {
    const created = await run('sites_create_item', { siteUrl: SITE, list: 'Tasks', fields: { Title: 'Patch servers', Priority: 2 } }, graph((call) => ({ id: '9', fields: call.body.fields })));
    expect(created.calls.at(-1)!.body).toEqual({ fields: { Title: 'Patch servers', Priority: 2 } });
    expect(created.json()).toMatchObject({ ok: true, id: '9' });
    const changed = await run('sites_update_item', { siteUrl: SITE, list: 'Tasks', itemId: '9', fields: { Status: 'Done' } }, graph((call) => call.body));
    expect(changed.calls.at(-1)).toMatchObject({ method: 'PATCH', body: { Status: 'Done' } });
    const bad = await run('sites_update_item', { siteUrl: SITE, list: 'Tasks', itemId: '9', fields: { 'Bad name': 1 } }, graph(() => ({})));
    expect(bad.text).toContain('is not a column');
  });

  it('creates a list with typed columns', async () => {
    const { calls } = await run(
      'sites_create_list',
      { siteUrl: SITE, displayName: 'Assets', columns: [{ name: 'Status', type: 'choice', choices: ['In use', 'Spare'] }, { name: 'Bought', displayName: 'Bought on', type: 'date' }] },
      graph(() => ({ id: 'new' })),
    );
    expect(calls.at(-1)!.body).toEqual({
      displayName: 'Assets',
      columns: [
        { name: 'Status', displayName: 'Status', choice: { choices: ['In use', 'Spare'], displayAs: 'dropDownMenu', allowTextEntry: false } },
        { name: 'Bought', displayName: 'Bought on', dateTime: { format: 'dateOnly' } },
      ],
      list: { template: 'genericList' },
    });
    const missing = await run('sites_add_column', { siteUrl: SITE, list: 'Assets', column: { name: 'Status', type: 'choice' } }, graph(() => ({})));
    expect(missing.text).toContain('give its "choices"');
  });
});
