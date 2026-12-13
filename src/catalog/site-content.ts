/**
 * What is on a SharePoint site, as the signed-in person: its native pages, which page it opens
 * on, and its recycle bin. Like the other "sites" tools, these take the site's address and work
 * only on the sites on the operator's allow-list (SHAREPOINT_SITES).
 *
 * Pages go through Microsoft Graph. The home page and the recycle bin are not in Graph for
 * ordinary sites, so they go through SharePoint's own REST API, with a SharePoint token from the
 * same sign-in.
 */
import { segment, type Graph } from '../graph.ts';
import { checkOutboundHtml } from '../html.ts';
import { ArgumentError } from '../schema.ts';
import type { SharePoint } from '../sharepoint.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { cursor, done, flag, id, outcomes, text, top } from './helpers.ts';
import { DATA_NOTE, graphSite, LIST_READ, LIST_WRITE, NAV_READ, NAV_WRITE, navigation, printable, siteUrl } from './sites.ts';

/** Restoring needs only the right to edit what comes back. */
const RESTORE = ['AllSites.Write'];

// --- pages ------------------------------------------------------------------

const pageId = id('Id of the page, from sites_list_pages.');
const PAGE_FIELDS = 'id,name,title,description,webUrl,pageLayout,promotionKind,publishingState,lastModifiedDateTime,lastModifiedBy';
const PAGE_NAME = '^[A-Za-z0-9][A-Za-z0-9 ._-]{0,120}$';

/** How many columns each section layout has, and how wide each is out of 12. */
const LAYOUTS: Record<string, number[]> = {
  oneColumn: [12],
  twoColumns: [6, 6],
  threeColumns: [4, 4, 4],
  oneThirdLeftColumn: [4, 8],
  oneThirdRightColumn: [8, 4],
  fullWidth: [12],
};
const MAX_PAGE_HTML = 500_000;

const sections: JsonSchema = {
  type: 'array',
  minItems: 1,
  maxItems: 20,
  description:
    'The page content, top to bottom, in sections. Each section has a layout and one HTML text per column. The HTML is simple formatting only: ' +
    'headings, paragraphs, lists, tables, links, bold and italic. Styles, scripts, images and embedded content are refused, and SharePoint applies the site\'s own look.',
  items: {
    type: 'object',
    properties: {
      layout: { type: 'string', enum: Object.keys(LAYOUTS), description: 'Column layout (default oneColumn). fullWidth works only on communication sites.' },
      emphasis: { type: 'string', enum: ['none', 'neutral', 'soft', 'strong'], description: 'Background shading of the section (default none).' },
      columns: {
        type: 'array',
        minItems: 1,
        maxItems: 3,
        items: { type: 'string', maxLength: 100_000 },
        description: 'The HTML of each column, left to right: one for oneColumn and fullWidth, two for twoColumns and the one-third layouts, three for threeColumns. "" leaves a column empty.',
      },
    },
    required: ['columns'],
    additionalProperties: false,
  },
};

interface SectionInput {
  layout?: string;
  emphasis?: string;
  columns: string[];
}

/** The page content as Graph's canvasLayout: one text web part per column, every HTML checked. */
function canvasLayout(input: SectionInput[]): Record<string, unknown> {
  let total = 0;
  const horizontalSections = input.map((section, sectionIndex) => {
    const layout = section.layout ?? 'oneColumn';
    const widths = LAYOUTS[layout]!;
    if (section.columns.length !== widths.length) {
      throw new ArgumentError(`sections[${sectionIndex}]: the ${layout} layout has ${widths.length} column(s), but ${section.columns.length} were given.`);
    }
    return {
      id: String(sectionIndex + 1),
      layout,
      emphasis: section.emphasis ?? 'none',
      columns: section.columns.map((html, columnIndex) => {
        total += html.length;
        if (html.trim()) checkOutboundHtml(html, `sections[${sectionIndex}].columns[${columnIndex}]`);
        return {
          id: String(columnIndex + 1),
          width: widths[columnIndex],
          webparts: html.trim() ? [{ '@odata.type': '#microsoft.graph.textWebPart', id: crypto.randomUUID(), innerHtml: html }] : [],
        };
      }),
    };
  });
  if (total > MAX_PAGE_HTML) throw new ArgumentError(`The page's HTML is ${total} characters, more than the ${MAX_PAGE_HTML} this server sends.`);
  return { horizontalSections };
}

function pageOf(entry: any): Record<string, unknown> {
  return {
    id: entry?.id,
    name: entry?.name,
    title: entry?.title,
    ...(entry?.description ? { description: entry.description } : {}),
    webUrl: entry?.webUrl,
    ...(entry?.pageLayout ? { pageLayout: entry.pageLayout } : {}),
    ...(entry?.promotionKind === 'newsPost' ? { news: true } : {}),
    ...(entry?.publishingState ? { state: entry.publishingState.level, version: entry.publishingState.versionId } : {}),
    lastModifiedDateTime: entry?.lastModifiedDateTime,
    ...(entry?.lastModifiedBy?.user?.displayName ? { lastModifiedBy: entry.lastModifiedBy.user.displayName } : {}),
  };
}

/** A page's content as the assistant reads it: sections, columns, and each web part's HTML or kind. */
function contentOf(canvas: any): unknown[] {
  const parts = (webparts: unknown) =>
    (Array.isArray(webparts) ? webparts : []).map((part: any) =>
      typeof part?.innerHtml === 'string' ? { html: part.innerHtml } : { webPart: printable(part?.data?.title, 200) || 'web part', webPartType: part?.webPartType },
    );
  const sectionsOut: unknown[] = (Array.isArray(canvas?.horizontalSections) ? canvas.horizontalSections : []).map((section: any) => ({
    layout: section?.layout,
    ...(section?.emphasis && section.emphasis !== 'none' ? { emphasis: section.emphasis } : {}),
    columns: (Array.isArray(section?.columns) ? section.columns : []).map((column: any) => ({ width: column?.width, parts: parts(column?.webparts) })),
  }));
  if (canvas?.verticalSection) sectionsOut.push({ layout: 'verticalSection', columns: [{ parts: parts(canvas.verticalSection.webparts) }] });
  return sectionsOut;
}

function pagePath(site: string, idValue: string): string {
  return `${site}/pages/${segment(idValue)}/microsoft.graph.sitePage`;
}

async function publish(graph: Graph, site: string, idValue: string): Promise<void> {
  await graph.json({ method: 'POST', path: `${pagePath(site, idValue)}/publish` });
}

// --- home page and recycle bin (SharePoint REST) -----------------------------

/** The page a site opens on, relative to the site, e.g. "SitePages/Home.aspx". */
async function welcomePage(sp: SharePoint): Promise<string> {
  const folder = await sp.call({ path: '/web/rootfolder', query: { $select: 'WelcomePage' } });
  return typeof folder?.WelcomePage === 'string' ? folder.WelcomePage : '';
}

const RECYCLE_TYPES: Record<number, string> = { 1: 'file', 2: 'file version', 3: 'list item', 4: 'list', 5: 'folder', 6: 'folder', 7: 'attachment', 8: 'list item version', 10: 'site', 11: 'app' };

function binItemOf(entry: any): Record<string, unknown> {
  return {
    id: entry?.Id,
    name: printable(entry?.LeafName || entry?.Title, 400),
    type: RECYCLE_TYPES[Number(entry?.ItemType)] ?? 'other',
    from: printable(entry?.DirName, 1000),
    deletedDateTime: entry?.DeletedDate,
    ...(entry?.DeletedByName ? { deletedBy: printable(entry.DeletedByName, 200) } : {}),
    ...(entry?.Size !== undefined ? { size: Number(entry.Size) } : {}),
  };
}

async function recycleBin(sp: SharePoint): Promise<any[]> {
  const items = await sp.call({
    path: '/web/RecycleBin',
    query: { $select: 'Id,Title,LeafName,DirName,ItemType,DeletedDate,DeletedByName,Size', $orderby: 'DeletedDate desc', $top: '500' },
  });
  return Array.isArray(items) ? items : [];
}

const tools: Omit<ToolSpec, 'profile' | 'category'>[] = [
  // --- pages ------------------------------------------------------------------
  {
    name: 'sites_list_pages',
    access: 'read',
    title: 'List the pages of a site',
    description: "The native SharePoint pages (and news posts) of a site, with each page's id, name, title, address and whether it is published.",
    input: { siteUrl, top: top(50, 200), cursor },
    required: ['siteUrl'],
    scopes: LIST_READ,
    keywords: ['sharepoint', 'pages', 'site pages', 'news', 'intranet', 'aspx'],
    async run(graph, a) {
      const page = await graph.list({ path: `${await graphSite(graph, a.siteUrl)}/pages/microsoft.graph.sitePage`, query: { $select: PAGE_FIELDS, $top: a.top ?? 50 }, cursor: a.cursor });
      return { json: { ...page, value: page.value.map(pageOf) }, note: DATA_NOTE };
    },
  },
  {
    name: 'sites_get_page',
    access: 'read',
    title: 'Read a page',
    description: 'One native SharePoint page with its content: its sections, their columns, and the HTML of each text block. Other web parts are named but not opened.',
    input: { siteUrl, pageId },
    required: ['siteUrl', 'pageId'],
    scopes: LIST_READ,
    keywords: ['sharepoint', 'page', 'site page', 'news', 'content', 'read page'],
    async run(graph, a) {
      const found = await graph.json({ path: pagePath(await graphSite(graph, a.siteUrl), a.pageId), query: { $expand: 'canvasLayout' } });
      return { json: { ...pageOf(found), sections: contentOf(found?.canvasLayout) }, note: DATA_NOTE };
    },
  },
  {
    name: 'sites_create_page',
    access: 'write',
    title: 'Create a page',
    description:
      'Creates a native SharePoint page in the site\'s Site Pages library, from sections of simple HTML. It stays a draft, seen only by people who can edit the site, ' +
      'until it is published: set publish, or call sites_publish_page. With news it becomes a news post once published.',
    input: {
      siteUrl,
      name: { type: 'string', pattern: PAGE_NAME, description: 'File name of the page, e.g. "Backups" or "Backups.aspx". It becomes part of the page\'s address.' },
      title: text('The title shown at the top of the page.', 255),
      description: text('A short summary, shown where the page is listed or shared.', 1000),
      sections,
      news: flag('Make it a news post. Cannot be undone through these tools.'),
      showComments: flag('Show the comments box at the bottom (default false).'),
      publish: flag('Publish at once, so everyone who can open the site sees it.'),
    },
    required: ['siteUrl', 'name', 'title', 'sections'],
    scopes: LIST_WRITE,
    keywords: ['sharepoint', 'new page', 'create page', 'site page', 'news post', 'intranet', 'publish', 'aspx'],
    async run(graph, a) {
      const site = await graphSite(graph, a.siteUrl);
      const name = /\.aspx$/i.test(a.name) ? a.name : `${a.name}.aspx`;
      const created = await graph.json({
        method: 'POST',
        path: `${site}/pages`,
        body: {
          '@odata.type': '#microsoft.graph.sitePage',
          name,
          title: a.title,
          ...(a.description ? { description: a.description } : {}),
          pageLayout: 'article',
          promotionKind: a.news ? 'newsPost' : 'page',
          showComments: a.showComments === true,
          showRecommendedPages: false,
          canvasLayout: canvasLayout(a.sections),
        },
      });
      if (typeof created?.id !== 'string') throw new ArgumentError('Microsoft Graph did not say what id the new page got. List the pages to check whether it was created.');
      if (a.publish) await publish(graph, site, created.id);
      return done(a.publish ? 'Page created and published.' : 'Page created as a draft. Publish it with sites_publish_page when it is ready.', {
        id: created.id,
        name: created.name ?? name,
        webUrl: created.webUrl,
        published: a.publish === true,
      });
    },
  },
  {
    name: 'sites_update_page',
    access: 'write',
    title: 'Change a page',
    description:
      'Changes a native SharePoint page. sections replaces the whole content of the page: read it with sites_get_page first and send it back changed. ' +
      'Changes are a draft until published: set publish, or call sites_publish_page. Pages made of web parts other than text lose them when sections is given.',
    input: {
      siteUrl,
      pageId,
      title: text('New title.', 255),
      description: text('New summary.', 1000),
      sections,
      publish: flag('Publish the changes at once.'),
    },
    required: ['siteUrl', 'pageId'],
    scopes: LIST_WRITE,
    keywords: ['sharepoint', 'edit page', 'update page', 'site page', 'news', 'content'],
    async run(graph, a) {
      if (a.title === undefined && a.description === undefined && a.sections === undefined && !a.publish) {
        throw new ArgumentError('Give "title", "description", "sections" or "publish".');
      }
      const site = await graphSite(graph, a.siteUrl);
      if (a.title !== undefined || a.description !== undefined || a.sections !== undefined) {
        await graph.json({
          method: 'PATCH',
          path: pagePath(site, a.pageId),
          body: {
            '@odata.type': '#microsoft.graph.sitePage',
            ...(a.title !== undefined ? { title: a.title } : {}),
            ...(a.description !== undefined ? { description: a.description } : {}),
            ...(a.sections !== undefined ? { canvasLayout: canvasLayout(a.sections) } : {}),
          },
        });
      }
      if (a.publish) await publish(graph, site, a.pageId);
      return done(a.publish ? 'Page changed and published.' : 'Page changed. The changes are a draft until it is published.', { id: a.pageId, published: a.publish === true });
    },
  },
  {
    name: 'sites_publish_page',
    access: 'write',
    title: 'Publish a page',
    description: 'Publishes the current draft of a native SharePoint page, so everyone who can open the site sees it. A news post also appears in the site\'s news.',
    input: { siteUrl, pageId },
    required: ['siteUrl', 'pageId'],
    scopes: LIST_WRITE,
    keywords: ['sharepoint', 'publish', 'page', 'news post', 'go live'],
    async run(graph, a) {
      await publish(graph, await graphSite(graph, a.siteUrl), a.pageId);
      return done('Page published.', { id: a.pageId });
    },
  },
  {
    name: 'sites_delete_page',
    access: 'delete',
    title: 'Delete a page',
    description: "Deletes a native SharePoint page. The site's home page is refused: choose another with sites_set_home_page first. Says whether the page is in the site's recycle bin afterwards.",
    input: { siteUrl, pageId },
    required: ['siteUrl', 'pageId'],
    scopes: LIST_WRITE,
    sharePointScopes: NAV_READ,
    keywords: ['sharepoint', 'delete page', 'remove page', 'site page', 'news'],
    async run(graph, a) {
      const site = await graphSite(graph, a.siteUrl);
      const page = await graph.json({ path: pagePath(site, a.pageId), query: { $select: 'id,name,title,webUrl' } });
      const name = typeof page?.name === 'string' ? page.name : '';
      if (!name) throw new ArgumentError('Microsoft Graph did not say what the page is called, so it was not deleted.');
      const sp = navigation(graph, a.siteUrl, NAV_READ);
      const home = await welcomePage(sp);
      if (home.toLowerCase().split('/').pop() === name.toLowerCase()) {
        throw new ArgumentError(`"${name}" is the site's home page. Make another page the home page with sites_set_home_page first.`);
      }
      await graph.json({ method: 'DELETE', path: `${site}/pages/${segment(a.pageId)}` });
      let recycled: Record<string, unknown> = { inRecycleBin: 'unknown' };
      try {
        const match = (await recycleBin(sp)).find((entry) => String(entry?.LeafName ?? '').toLowerCase() === name.toLowerCase());
        recycled = match ? { inRecycleBin: true, recycleBinId: match.Id } : { inRecycleBin: false };
      } catch {
        // The page is gone either way; only the answer about where it went is missing.
      }
      return done('Page deleted.', { name, title: page.title, ...recycled });
    },
  },

  // --- home page ----------------------------------------------------------------
  {
    name: 'sites_get_home_page',
    access: 'read',
    title: 'Show the home page of a site',
    description: 'Which page a SharePoint site opens on, e.g. SitePages/Home.aspx.',
    input: { siteUrl },
    required: ['siteUrl'],
    scopes: [],
    sharePointScopes: NAV_READ,
    keywords: ['sharepoint', 'home page', 'homepage', 'landing page', 'welcome page', 'start page'],
    async run(graph, a) {
      const sp = navigation(graph, a.siteUrl, NAV_READ);
      const page = await welcomePage(sp);
      return { json: { site: sp.site.url, homePage: page, url: page ? `${sp.site.url}/${page}` : sp.site.url } };
    },
  },
  {
    name: 'sites_set_home_page',
    access: 'write',
    title: 'Set the home page of a site',
    description: "Makes a page in the site's Site Pages library the page the site opens on, for everyone. Returns the previous home page, so it can be set back.",
    input: {
      siteUrl,
      page: { type: 'string', pattern: PAGE_NAME, description: 'File name of the page in Site Pages, e.g. "Home.aspx" or "Backups" (from sites_list_pages).' },
    },
    required: ['siteUrl', 'page'],
    scopes: [],
    sharePointScopes: NAV_WRITE,
    keywords: ['sharepoint', 'home page', 'homepage', 'landing page', 'welcome page', 'make homepage'],
    async run(graph, a) {
      const sp = navigation(graph, a.siteUrl, NAV_WRITE);
      const name = /\.aspx$/i.test(a.page) ? a.page : `${a.page}.aspx`;
      const file = await sp
        .call({ path: '/web/GetFileByServerRelativePath(decodedurl=@f)', query: { '@f': `'${sp.site.path}/SitePages/${name}'`, $select: 'Exists,Name' } })
        .catch((error) => {
          if (error?.status === 404) return { Exists: false };
          throw error;
        });
      if (file?.Exists === false) throw new ArgumentError(`There is no page "${name}" in this site's Site Pages library. List them with sites_list_pages.`);
      const previous = await welcomePage(sp);
      const target = `SitePages/${name}`;
      if (previous.toLowerCase() === target.toLowerCase()) return done('That page is already the home page.', { homePage: previous, previous });
      await sp.call({ path: '/web/rootfolder', as: 'MERGE', body: { __metadata: { type: 'SP.Folder' }, WelcomePage: target } });
      return done('Home page set.', { homePage: target, previous });
    },
  },

  // --- recycle bin --------------------------------------------------------------
  {
    name: 'sites_list_recycle_bin',
    access: 'read',
    title: "List a site's recycle bin",
    description:
      "What was deleted from a SharePoint site and can still be restored (files, pages, folders, list items, lists), newest first, with who deleted it. Looks at the latest 500.",
    input: { siteUrl, name: text('Only items whose name contains this.', 200), top: top(50, 200) },
    required: ['siteUrl'],
    scopes: [],
    sharePointScopes: NAV_READ,
    keywords: ['sharepoint', 'recycle bin', 'deleted', 'trash', 'restore', 'undelete', 'recover'],
    async run(graph, a) {
      const sp = navigation(graph, a.siteUrl, NAV_READ);
      const wanted = typeof a.name === 'string' ? a.name.toLowerCase() : '';
      const items = (await recycleBin(sp)).map(binItemOf).filter((entry) => !wanted || String(entry.name).toLowerCase().includes(wanted));
      return { json: { site: sp.site.url, count: items.length, value: items.slice(0, a.top ?? 50) }, note: DATA_NOTE };
    },
  },
  {
    name: 'sites_restore_from_recycle_bin',
    access: 'write',
    title: 'Restore from a site\'s recycle bin',
    description: 'Puts deleted items back where they were deleted from, by their ids from sites_list_recycle_bin. Fails for an item whose original place is gone.',
    input: {
      siteUrl,
      ids: { type: 'array', minItems: 1, maxItems: 20, items: { type: 'string', format: 'uuid' }, description: 'Ids of the items, from sites_list_recycle_bin.' },
    },
    required: ['siteUrl', 'ids'],
    scopes: [],
    sharePointScopes: RESTORE,
    keywords: ['sharepoint', 'recycle bin', 'restore', 'undelete', 'recover', 'deleted'],
    async run(graph, a) {
      const sp = navigation(graph, a.siteUrl, RESTORE);
      return outcomes(graph, (a.ids as string[]).map((entry) => entry.toLowerCase()), async (entry) => {
        await sp.call({ method: 'POST', path: `/web/RecycleBin('${entry}')/restore()` });
      });
    },
  },
];

export const siteContentTools: ToolSpec[] = tools.map((tool) => ({ ...tool, profile: 'user', category: 'sites' }));
