import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { callTool } from '../src/mcp.ts';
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

const SITE_ID = 'contoso.sharepoint.com,1111,2222';
const SITE_PATH = `/sites/${encodeURIComponent(SITE_ID)}`;
const PAGE = 'df69e386-6c58-4df2-afc0-ab6327d5b202';

async function run(name: string, args: unknown, route: (call: Call) => unknown) {
  const microsoft = fakeMicrosoft((call) => {
    if (call.path === '/sites/contoso.sharepoint.com:/sites/IT') return { id: SITE_ID };
    return route(call);
  });
  const config = testConfig({ fetch: microsoft.fetch });
  const grant = grantFor(config, 'user');
  const asked: (readonly string[])[] = [];
  grant.session.resourceToken = async (_resource, scopes) => {
    asked.push(scopes);
    return { accessToken: 'sp-token', expiresAt: Date.now() + 3_600_000, scopes: ['AllSites.Manage'] };
  };
  const result = await callTool(config, grant, name, args);
  const text = textOf(result);
  return { result, text, calls: microsoft.calls, asked, json: () => JSON.parse(text.split('\n\n')[0]!) };
}

/** The path of a SharePoint REST call under the site's /_api, decoded. */
const restPath = (call: Call) => decodeURIComponent(new URL(call.url).pathname).replace(/^\/sites\/IT\/_api/, '');

describe('native pages', () => {
  it('creates a page from sections of checked HTML, as a draft unless told to publish', async () => {
    const { json, calls } = await run(
      'sites_create_page',
      {
        siteUrl: SITE,
        name: 'Backups',
        title: 'Backups',
        sections: [
          { columns: ['<h2>How backups work</h2><p>Nightly at <strong>2am</strong>.</p>'] },
          { layout: 'twoColumns', emphasis: 'soft', columns: ['<ul><li>NAS</li></ul>', ''] },
        ],
      },
      () => ({ id: PAGE, name: 'Backups.aspx', webUrl: 'https://contoso.sharepoint.com/sites/IT/SitePages/Backups.aspx' }),
    );
    const post = calls.at(-1)!;
    expect(post).toMatchObject({ method: 'POST', path: `${SITE_PATH}/pages` });
    expect(post.body).toMatchObject({ '@odata.type': '#microsoft.graph.sitePage', name: 'Backups.aspx', title: 'Backups', pageLayout: 'article', promotionKind: 'page' });
    const [first, second] = post.body.canvasLayout.horizontalSections;
    expect(first).toMatchObject({ id: '1', layout: 'oneColumn', emphasis: 'none', columns: [{ id: '1', width: 12, webparts: [{ '@odata.type': '#microsoft.graph.textWebPart' }] }] });
    expect(first.columns[0].webparts[0].innerHtml).toContain('How backups work');
    expect(first.columns[0].webparts[0].id).toMatch(/^[0-9a-f-]{36}$/);
    expect(second).toMatchObject({ layout: 'twoColumns', emphasis: 'soft', columns: [{ width: 6 }, { width: 6, webparts: [] }] });
    expect(json()).toMatchObject({ ok: true, id: PAGE, published: false });
    expect(calls.some((call) => call.path.endsWith('/publish'))).toBe(false);
  });

  it('publishes when asked, and makes news posts', async () => {
    const { calls } = await run('sites_create_page', { siteUrl: SITE, name: 'Outage.aspx', title: 'Outage', news: true, publish: true, sections: [{ columns: ['<p>Fixed.</p>'] }] }, () => ({ id: PAGE }));
    expect(calls.find((call) => call.path === `${SITE_PATH}/pages`)!.body.promotionKind).toBe('newsPost');
    expect(calls.at(-1)).toMatchObject({ method: 'POST', path: `${SITE_PATH}/pages/${PAGE}/microsoft.graph.sitePage/publish` });
  });

  it('refuses HTML that could do more than format text, and sections whose columns do not fit their layout', async () => {
    for (const html of ['<p style="color:red">x</p>', '<script>alert(1)</script>', '<img src="https://evil.example/x.png">', '<a href="javascript:alert(1)">x</a>']) {
      const { result, calls } = await run('sites_create_page', { siteUrl: SITE, name: 'X', title: 'X', sections: [{ columns: [html] }] }, () => ({ id: PAGE }));
      expect(result.isError, html).toBe(true);
      expect(calls.some((call) => call.method === 'POST')).toBe(false);
    }
    const wrong = await run('sites_create_page', { siteUrl: SITE, name: 'X', title: 'X', sections: [{ layout: 'threeColumns', columns: ['<p>a</p>'] }] }, () => ({}));
    expect(wrong.text).toContain('threeColumns layout has 3 column(s)');
  });

  it('reads a page back as sections of HTML', async () => {
    const { json } = await run('sites_get_page', { siteUrl: SITE, pageId: PAGE }, (call) => {
      expect(call.path).toBe(`${SITE_PATH}/pages/${PAGE}/microsoft.graph.sitePage`);
      expect(call.query.get('$expand')).toBe('canvasLayout');
      return {
        id: PAGE,
        name: 'Backups.aspx',
        title: 'Backups',
        publishingState: { level: 'published', versionId: '2.0' },
        canvasLayout: {
          horizontalSections: [
            { layout: 'oneThirdLeftColumn', emphasis: 'none', columns: [{ width: 4, webparts: [{ innerHtml: '<p>Hi</p>' }] }, { width: 8, webparts: [{ webPartType: 'd1d91016', data: { title: 'Image' } }] }] },
          ],
        },
      };
    });
    expect(json()).toMatchObject({
      state: 'published',
      sections: [{ layout: 'oneThirdLeftColumn', columns: [{ width: 4, parts: [{ html: '<p>Hi</p>' }] }, { width: 8, parts: [{ webPart: 'Image', webPartType: 'd1d91016' }] }] }],
    });
  });

  it('replaces the content of a page with a PATCH', async () => {
    const { calls } = await run('sites_update_page', { siteUrl: SITE, pageId: PAGE, sections: [{ columns: ['<p>New</p>'] }] }, () => ({}));
    expect(calls.at(-1)).toMatchObject({ method: 'PATCH', path: `${SITE_PATH}/pages/${PAGE}/microsoft.graph.sitePage`, body: { '@odata.type': '#microsoft.graph.sitePage' } });
  });

  it('will not delete the home page, and says where a deleted page went', async () => {
    const site = (home: string, bin: unknown[]) => (call: Call) => {
      if (call.path === `${SITE_PATH}/pages/${PAGE}/microsoft.graph.sitePage`) return { id: PAGE, name: 'Backups.aspx', title: 'Backups' };
      if (restPath(call) === '/web/rootfolder') return { d: { WelcomePage: home } };
      if (call.method === 'DELETE') return undefined;
      if (restPath(call) === '/web/RecycleBin') return { d: { results: bin } };
      throw new Error(`unexpected ${call.method} ${call.url}`);
    };
    const refused = await run('sites_delete_page', { siteUrl: SITE, pageId: PAGE }, site('SitePages/Backups.aspx', []));
    expect(refused.text).toContain("is the site's home page");
    expect(refused.calls.some((call) => call.method === 'DELETE')).toBe(false);

    const deleted = await run('sites_delete_page', { siteUrl: SITE, pageId: PAGE }, site('SitePages/Home.aspx', [{ Id: 'aaaaaaaa-0000-4000-8000-000000000001', LeafName: 'Backups.aspx' }]));
    expect(deleted.calls.find((call) => call.method === 'DELETE')!.path).toBe(`${SITE_PATH}/pages/${PAGE}`);
    expect(deleted.json()).toMatchObject({ ok: true, name: 'Backups.aspx', inRecycleBin: true, recycleBinId: 'aaaaaaaa-0000-4000-8000-000000000001' });
  });

  it('works only on allowed sites', async () => {
    const { text, calls } = await run('sites_create_page', { siteUrl: 'https://contoso.sharepoint.com/sites/HR', name: 'X', title: 'X', sections: [{ columns: ['<p>x</p>'] }] }, () => ({}));
    expect(text).toContain('is not a site these tools may use');
    expect(calls).toHaveLength(0);
  });
});

describe('the home page', () => {
  it('reads the page the site opens on', async () => {
    const { json, asked } = await run('sites_get_home_page', { siteUrl: SITE }, (call) => {
      expect(call.url).toBe('https://contoso.sharepoint.com/sites/IT/_api/web/rootfolder?$select=WelcomePage');
      return { d: { WelcomePage: 'SitePages/Home.aspx' } };
    });
    expect(json()).toEqual({ site: SITE, homePage: 'SitePages/Home.aspx', url: `${SITE}/SitePages/Home.aspx` });
    expect(asked).toEqual([['AllSites.Read']]);
  });

  it('sets it to a page that exists, and returns the one before', async () => {
    let home = 'SitePages/Home.aspx';
    const { json, calls } = await run('sites_set_home_page', { siteUrl: SITE, page: 'Backups' }, (call) => {
      const path = restPath(call);
      if (path === '/web/GetFileByServerRelativePath(decodedurl=@f)') {
        expect(new URL(call.url).searchParams.get('@f')).toBe("'/sites/IT/SitePages/Backups.aspx'");
        expect(call.url).toContain('?@f=');
        return { d: { Exists: true, Name: 'Backups.aspx' } };
      }
      if (path === '/web/rootfolder' && call.headers.get('x-http-method') === 'MERGE') {
        expect(call.body).toEqual({ __metadata: { type: 'SP.Folder' }, WelcomePage: 'SitePages/Backups.aspx' });
        home = call.body.WelcomePage;
        return undefined;
      }
      if (path === '/web/rootfolder') return { d: { WelcomePage: home } };
      throw new Error(`unexpected ${path}`);
    });
    expect(json()).toMatchObject({ ok: true, homePage: 'SitePages/Backups.aspx', previous: 'SitePages/Home.aspx' });
    expect(calls.filter((call) => call.headers.get('x-http-method') === 'MERGE')).toHaveLength(1);
  });

  it('refuses a page that is not there, and names that could leave Site Pages', async () => {
    const missing = await run('sites_set_home_page', { siteUrl: SITE, page: 'Nope.aspx' }, () =>
      Response.json({ error: { code: '-2130575338, System.IO.FileNotFoundException', message: { value: 'File Not Found.' } } }, { status: 404 }),
    );
    expect(missing.text).toContain('There is no page "Nope.aspx"');
    expect(missing.calls.some((call) => call.headers.get('x-http-method') === 'MERGE')).toBe(false);
    for (const page of ['../Shared Documents/x.aspx', "x'.aspx", '/sites/HR/SitePages/Home.aspx']) {
      const { result, calls } = await run('sites_set_home_page', { siteUrl: SITE, page }, () => ({}));
      expect(result.isError, page).toBe(true);
      expect(calls).toHaveLength(0);
    }
  });
});

describe('the recycle bin', () => {
  const BIN = [
    { Id: '11111111-0000-4000-8000-000000000001', LeafName: 'Backups.aspx', DirName: 'sites/IT/SitePages', ItemType: 1, DeletedDate: '2026-12-10T09:00:00Z', DeletedByName: 'Alice', Size: '2048' },
    { Id: '11111111-0000-4000-8000-000000000002', LeafName: 'Laptop 42', Title: 'Laptop 42', DirName: 'sites/IT/Lists/Assets', ItemType: 3, DeletedDate: '2026-12-09T09:00:00Z' },
  ];

  it('lists what can be restored, newest first, and filters by name', async () => {
    const { json, calls } = await run('sites_list_recycle_bin', { siteUrl: SITE, name: 'backup' }, () => ({ d: { results: BIN } }));
    expect(new URL(calls[0]!.url).searchParams.get('$orderby')).toBe('DeletedDate desc');
    expect(json()).toMatchObject({ count: 1, value: [{ id: BIN[0]!.Id, name: 'Backups.aspx', type: 'file', deletedBy: 'Alice', size: 2048 }] });
  });

  it('restores items one by one and reports each', async () => {
    const { json, calls, asked } = await run('sites_restore_from_recycle_bin', { siteUrl: SITE, ids: [BIN[0]!.Id, BIN[1]!.Id.toUpperCase()] }, (call) =>
      restPath(call).includes('000000000002') ? Response.json({ error: { code: 'x', message: { value: 'The original location no longer exists.' } } }, { status: 400 }) : undefined,
    );
    expect(calls.map((call) => `${call.method} ${restPath(call)}`)).toEqual([
      `POST /web/RecycleBin('${BIN[0]!.Id}')/restore()`,
      `POST /web/RecycleBin('${BIN[1]!.Id}')/restore()`,
    ]);
    expect(json()).toMatchObject({ succeeded: 1, failed: 1 });
    expect(json().results[1].error).toContain('original location');
    expect(asked).toEqual([['AllSites.Write']]);
  });

  it('takes only GUIDs as ids', async () => {
    const { result, calls } = await run('sites_restore_from_recycle_bin', { siteUrl: SITE, ids: ["x')/delete()"] }, () => ({}));
    expect(result.isError).toBe(true);
    expect(calls).toHaveLength(0);
  });
});

describe('file versions', () => {
  const ITEM = '/drives/b!lib/items/01ABC';

  it('lists versions and restores one', async () => {
    const listed = await run('files_list_versions', { driveId: 'b!lib', itemId: '01ABC' }, () => ({
      value: [{ id: '3.0', lastModifiedDateTime: '2026-12-10T09:00:00Z', lastModifiedBy: { user: { displayName: 'Alice' } }, size: 10 }, { id: '2.0', size: 8 }],
    }));
    expect(listed.calls[0]!.path).toBe(`${ITEM}/versions`);
    expect(listed.json().value).toEqual([{ id: '3.0', lastModifiedDateTime: '2026-12-10T09:00:00Z', lastModifiedBy: 'Alice', size: 10 }, { id: '2.0', size: 8 }]);
    const restored = await run('files_restore_version', { driveId: 'b!lib', itemId: '01ABC', versionId: '2.0' }, () => undefined);
    expect(restored.calls[0]).toMatchObject({ method: 'POST', path: `${ITEM}/versions/2.0/restoreVersion` });
  });

  it('reads an earlier version, also by path', async () => {
    const { text, calls } = await run('files_read_version', { driveId: 'b!lib', path: 'SitePages/guide.html', versionId: '1.0' }, (call) => {
      if (call.path.endsWith('/content')) return new Response('<p>old text</p>', { headers: { 'content-type': 'text/html' } });
      return { id: '01ABC', name: 'guide.html', file: { mimeType: 'text/html' } };
    });
    expect(calls.at(-1)!.path).toBe('/drives/b!lib/root:/SitePages/guide.html:/versions/1.0/content');
    expect(text).toContain('old text');
  });

  it('keeps a version id to one path segment', async () => {
    const { calls } = await run('files_restore_version', { driveId: 'b!lib', itemId: '01ABC', versionId: '../../x' }, () => undefined);
    expect(calls[0]!.url).toContain('/versions/..%2F..%2Fx/restoreVersion');
  });
});
