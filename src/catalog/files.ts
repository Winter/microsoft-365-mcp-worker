/** OneDrive and SharePoint files as the signed-in person: search, read, upload, organise. */
import { renderFile } from '../extract.ts';
import { fromBase64, GraphError, segment, type Graph } from '../graph.ts';
import { ArgumentError } from '../schema.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { cursor, dateTime, done, each, flag, id, p, text, top, utc } from './helpers.ts';

const READ = ['Files.Read.All', 'Sites.Read.All'];
const WRITE = ['Files.ReadWrite.All'];
const MAX_UPLOAD_BYTES = 4 * 1024 * 1024;
/** Different files one files_compose call may read: each costs up to three requests. */
const MAX_COMPOSE_FILES = 10;

const driveId = id('Id of the drive (a OneDrive or a SharePoint document library), from files_search or files_list_drives. "me" is your own OneDrive.');
const itemId = id('Id of the file or folder. "root" is the top of the drive.');
const itemPath: JsonSchema = {
  type: 'string',
  minLength: 1,
  maxLength: 2000,
  description: 'Instead of itemId: the path from the top of the drive, e.g. "Reports/2026/Q1.xlsx".',
};
const name = (description: string): JsonSchema => ({ type: 'string', minLength: 1, maxLength: 400, pattern: '^[^\\\\/:*?"<>|]+$', description });
const ifExists: JsonSchema = { type: 'string', enum: ['fail', 'replace', 'rename'], description: 'fail (default), replace the existing file, or rename the new one.' };

const ITEM = 'id,name,size,webUrl,file,folder,package,createdDateTime,lastModifiedDateTime,lastModifiedBy,parentReference';

function drive(value: string): string {
  return value.toLowerCase() === 'me' ? '/me/drive' : p`/drives/${value}`;
}

/** The address of one item: by id, or by its path from the top of the drive. */
function item(a: { driveId: string; itemId?: string; path?: string }, fallback?: 'root'): string {
  if (a.itemId && a.path) throw new ArgumentError('Give "itemId" or "path", not both.');
  if (a.path) {
    const parts = a.path.split('/').filter(Boolean);
    if (!parts.length) return `${drive(a.driveId)}/root`;
    return `${drive(a.driveId)}/root:/${parts.map(segment).join('/')}:`;
  }
  const target = a.itemId ?? fallback;
  if (!target) throw new ArgumentError('"itemId" or "path" is required.');
  return target.toLowerCase() === 'root' ? `${drive(a.driveId)}/root` : `${drive(a.driveId)}${p`/items/${target}`}`;
}

/** The folder a new file goes in: by id, or the top of the drive. */
function folder(a: { driveId: string; parentItemId?: string }): string {
  return !a.parentItemId || a.parentItemId.toLowerCase() === 'root' ? `${drive(a.driveId)}/root` : `${drive(a.driveId)}${p`/items/${a.parentItemId}`}`;
}

/** Something under an item: "/items/{id}/children", or "/root:/a/b:/children" when it was addressed by path. */
function under(address: string, rest: string): string {
  return `${address}/${rest}`;
}

function shape(entry: any): Record<string, unknown> {
  return {
    id: entry.id,
    name: entry.name,
    kind: entry.folder ? 'folder' : entry.package ? 'package' : 'file',
    ...(entry.folder ? { childCount: entry.folder.childCount } : { size: entry.size, ...(entry.file?.mimeType ? { mimeType: entry.file.mimeType } : {}) }),
    driveId: entry.parentReference?.driveId,
    ...(entry.parentReference?.id ? { parentId: entry.parentReference.id } : {}),
    ...(entry.parentReference?.path ? { parentPath: String(entry.parentReference.path).replace(/^.*root:/, '') || '/' } : {}),
    modified: entry.lastModifiedDateTime,
    ...(entry.lastModifiedBy?.user?.displayName ? { modifiedBy: entry.lastModifiedBy.user.displayName } : {}),
    webUrl: entry.webUrl,
  };
}

const CONTENT: Record<string, JsonSchema> = {
  content: { type: 'string', minLength: 1, maxLength: 4_194_304, description: 'The file content as text. Use this for anything textual.' },
  contentBase64: { type: 'string', minLength: 1, maxLength: 5_600_000, description: 'The file content as base64, for binary files. Give "content" or this, not both.' },
  contentType: { type: 'string', maxLength: 200, pattern: '^[\\w.+-]+/[\\w.+-]+$', description: 'MIME type of the content. Worked out from the name when omitted.' },
};

function contentOf(a: { content?: string; contentBase64?: string }): Uint8Array {
  if ((a.content === undefined) === (a.contentBase64 === undefined)) throw new ArgumentError('Give exactly one of "content" or "contentBase64".');
  const bytes = a.content !== undefined ? new TextEncoder().encode(a.content) : fromBase64(a.contentBase64!, '"contentBase64"');
  if (bytes.length > MAX_UPLOAD_BYTES) throw new ArgumentError(`Uploads are limited to ${MAX_UPLOAD_BYTES / 1024 / 1024} MB per call.`);
  return bytes;
}

const UPLOAD_HOW =
  'PUT the whole file to uploadUrl from your shell, with a Content-Range header and no Authorization header: ' +
  'n=$(stat -c%s FILE); curl -sS -T FILE -H "Content-Range: bytes 0-$((n-1))/$n" "$uploadUrl". ' +
  'The answer to that PUT is the new file; files_get_item shows its quickXorHash. ' +
  'One PUT carries up to 60 MiB: send a bigger file in pieces whose sizes are multiples of 320 KiB. HTTP 409 means the name is taken. ' +
  'An empty file cannot be sent this way.';

interface Part {
  text?: string;
  driveId?: string;
  itemId?: string;
  path?: string;
}

const UTF8_BOM = [0xef, 0xbb, 0xbf];

/** The key a file part is read once under, however many times it appears. */
const fileKey = (part: Part) => JSON.stringify([part.driveId, part.itemId ?? null, part.path ?? null]);

/** The parts of a files_compose call, joined in order. Checks every part, and every file's size, before reading any content. */
async function compose(graph: Graph, parts: Part[]): Promise<Uint8Array> {
  const files = new Map<string, string>();
  parts.forEach((part, index) => {
    const where = `"parts[${index}]"`;
    const isFile = part.driveId !== undefined || part.itemId !== undefined || part.path !== undefined;
    if ((part.text !== undefined) === isFile) throw new ArgumentError(`${where} must have either "text", or "driveId" with "itemId" or "path".`);
    if (!isFile) return;
    if (!part.driveId || (part.itemId === undefined && part.path === undefined)) throw new ArgumentError(`${where} needs "driveId" with "itemId" or "path".`);
    files.set(fileKey(part), item(part as Part & { driveId: string }));
  });
  if (files.size > MAX_COMPOSE_FILES) throw new ArgumentError(`"parts" may name at most ${MAX_COMPOSE_FILES} different files.`);

  const encoder = new TextEncoder();
  const tooBig = `The result would be larger than ${MAX_UPLOAD_BYTES / 1024 / 1024} MB, which is as much as files_compose writes.`;
  const textSize = parts.reduce((sum, part) => sum + (part.text !== undefined ? encoder.encode(part.text).length : 0), 0);
  const addresses = [...files.values()];
  const sizes = await each(addresses, async (address) => {
    const entry = await graph.json({ path: address, query: { $select: 'id,name,size,file,folder,package' } });
    if (!entry.file) throw new ArgumentError(`${entry.name ? `"${entry.name}"` : 'That item'} is a ${entry.folder ? 'folder' : 'package'}, not a file. "parts" takes files only.`);
    return Number(entry.size) || 0;
  });
  if (textSize + sizes.reduce((sum, size) => sum + size, 0) > MAX_UPLOAD_BYTES) throw new ArgumentError(tooBig);
  const downloaded = await each(addresses, async (address) => (await graph.download({ path: `${address}/content` }, MAX_UPLOAD_BYTES)).bytes);
  const content = new Map([...files.keys()].map((key, index) => [key, downloaded[index]!]));

  const pieces = parts.map((part, index) => {
    if (part.text !== undefined) return encoder.encode(part.text);
    const bytes = content.get(fileKey(part))!;
    // A byte order mark belongs at the start of a file only: further in, it shows up as a stray character.
    return index > 0 && UTF8_BOM.every((byte, at) => bytes[at] === byte) ? bytes.subarray(UTF8_BOM.length) : bytes;
  });
  const joined = new Uint8Array(pieces.reduce((sum, piece) => sum + piece.length, 0));
  if (joined.length > MAX_UPLOAD_BYTES) throw new ArgumentError(tooBig);
  let offset = 0;
  for (const piece of pieces) {
    joined.set(piece, offset);
    offset += piece.length;
  }
  return joined;
}

async function search(graph: Graph, a: any, kind: 'file' | 'folder' | 'any'): Promise<Record<string, unknown>> {
  const terms = [
    a.query,
    kind === 'file' ? 'IsDocument:true' : kind === 'folder' ? 'ContentTypeId:0x0120*' : undefined,
    a.fileType ? `filetype:${String(a.fileType).replace(/[^A-Za-z0-9]/g, '')}` : undefined,
    a.author ? `author:"${String(a.author).replace(/"/g, '')}"` : undefined,
    a.site ? `path:"${String(a.site).replace(/"/g, '')}"` : undefined,
    a.modifiedAfter ? `LastModifiedTime>=${utc(a.modifiedAfter).slice(0, 10)}` : undefined,
    a.modifiedBefore ? `LastModifiedTime<=${utc(a.modifiedBefore).slice(0, 10)}` : undefined,
  ].filter(Boolean);
  const from = a.offset ?? 0;
  const size = a.top ?? 10;
  const { data } = await graph.call({
    method: 'POST',
    path: '/search/query',
    body: {
      requests: [
        {
          entityTypes: ['driveItem'],
          query: { queryString: terms.join(' ') },
          from,
          size,
          fields: ['id', 'name', 'size', 'webUrl', 'file', 'folder', 'createdDateTime', 'lastModifiedDateTime', 'lastModifiedBy', 'parentReference'],
        },
      ],
    },
  });
  const container = data?.value?.[0]?.hitsContainers?.[0] ?? {};
  const value = (container.hits ?? []).map((hit: any) => ({ ...shape(hit.resource ?? {}), ...(hit.summary ? { summary: String(hit.summary).replace(/<\/?c\d>|<ddd\/>/g, '') } : {}) }));
  return { value, total: container.total, ...(container.moreResultsAvailable ? { nextOffset: from + value.length } : {}) };
}

const tools: Omit<ToolSpec, 'profile' | 'category'>[] = [
  {
    name: 'files_search',
    access: 'read',
    title: 'Search files',
    description:
      'Searches OneDrive and SharePoint for files (or folders) you can open, by content, name or details. Returns each hit with its driveId and id: read one with files_read. ' +
      'More results: pass nextOffset as "offset".',
    input: {
      query: text('Words to look for in the content and name. SharePoint search syntax works too.', 500),
      kind: { type: 'string', enum: ['file', 'folder', 'any'], description: 'file (default), folder or any.' },
      fileType: { type: 'string', maxLength: 10, description: 'Only this extension, e.g. docx, xlsx, pdf.' },
      author: text('Only items by this author (name or address).', 200),
      site: text('Only items under this SharePoint address, e.g. https://contoso.sharepoint.com/sites/Finance.', 500),
      modifiedAfter: dateTime('Only items changed on or after this.'),
      modifiedBefore: dateTime('Only items changed on or before this.'),
      top: top(10, 50),
      offset: { type: 'integer', minimum: 0, maximum: 1000, description: 'How many results to skip (default 0).' },
    },
    required: ['query'],
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'document', 'documents', 'find', 'word', 'excel', 'powerpoint', 'pdf', 'spreadsheet', 'folder'],
    async run(graph, a) {
      return { json: await search(graph, a, a.kind ?? 'file') };
    },
  },
  {
    name: 'files_search_sites',
    access: 'read',
    title: 'Find SharePoint sites',
    description: 'Finds SharePoint sites you can open by name. Use a site\'s id with files_list_drives to reach its document libraries.',
    input: { query: text('Part of the site\'s name.', 200), top: top(10, 50) },
    required: ['query'],
    scopes: ['Sites.Read.All'],
    keywords: ['sharepoint', 'site', 'team site', 'intranet'],
    async run(graph, a) {
      return { json: await graph.list({ path: '/sites', query: { search: a.query, $select: 'id,displayName,name,description,webUrl', $top: a.top ?? 10 } }) };
    },
  },
  {
    name: 'files_list_drives',
    access: 'read',
    title: 'List drives',
    description: 'Your OneDrive, or with siteId the document libraries of a SharePoint site. Each drive\'s id is the driveId the other file tools take.',
    input: { siteId: id('Id of a SharePoint site, from files_search_sites. Omit for your own drives.') },
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'document library', 'libraries'],
    async run(graph, a) {
      return { json: await graph.list({ path: a.siteId ? p`/sites/${a.siteId}/drives` : '/me/drives', query: { $select: 'id,name,driveType,webUrl,description,quota' } }) };
    },
  },
  {
    name: 'files_list_children',
    access: 'read',
    title: 'List a folder',
    description: 'The files and folders inside a folder, by name. Without itemId or path it lists the top of the drive.',
    input: { driveId, itemId: id('Id of the folder. Omit for the top of the drive.'), path: itemPath, top: top(50, 200), cursor },
    required: ['driveId'],
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'directory', 'contents', 'browse'],
    async run(graph, a) {
      const page = await graph.list({ path: under(item(a, 'root'), 'children'), query: { $select: ITEM, $top: a.top ?? 50, $orderby: 'name' }, cursor: a.cursor });
      return { json: { ...page, value: page.value.map(shape) } };
    },
  },
  {
    name: 'files_get_item',
    access: 'read',
    title: 'Show a file or folder',
    description:
      'The details of one file or folder: its name, size, where it is, who changed it last, its web address and, for a file, its quickXorHash. Not its content: use files_read for that.',
    input: { driveId, itemId, path: itemPath },
    required: ['driveId'],
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'metadata', 'properties', 'details'],
    async run(graph, a) {
      const found = await graph.json({ path: item(a), query: { $select: ITEM } });
      // The hash SharePoint and OneDrive for work keep, to check an upload against the file it came from.
      const quickXorHash = found.file?.hashes?.quickXorHash;
      return { json: { ...shape(found), ...(typeof quickXorHash === 'string' ? { quickXorHash } : {}) } };
    },
  },
  {
    name: 'files_read',
    access: 'read',
    title: 'Read a file',
    description:
      'The content of a file up to 10 MB: text files as they are, Word, Excel and PowerPoint files as their extracted text. Long text is paged: follow the note at the end. ' +
      'Set asFile to get the file itself (up to 1 MB), which is the only way to get a PDF or an image.',
    input: {
      driveId,
      itemId,
      path: itemPath,
      offset: { type: 'integer', minimum: 0, description: 'Character to start from (default 0).' },
      asFile: flag('Return the file itself instead of its text.'),
    },
    required: ['driveId'],
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'open', 'download', 'content', 'document', 'word', 'excel', 'powerpoint', 'summarize'],
    async run(graph, a) {
      const address = item(a);
      const found = await graph.json({ path: address, query: { $select: 'id,name,size,file,folder' } });
      if (found.folder) throw new ArgumentError('That is a folder. List it with files_list_children.');
      const { bytes, mimeType } = await graph.download({ path: under(address, 'content') });
      return renderFile(bytes, found.name ?? 'file', found.file?.mimeType ?? mimeType, { offset: a.offset, maxChars: graph.maxResponseChars, asFile: a.asFile });
    },
  },

  {
    name: 'files_list_versions',
    access: 'read',
    title: 'List the versions of a file',
    description:
      'The saved versions of a file, newest first: each version\'s id, when it was saved, by whom and its size. The first is the current version. ' +
      'Read an older one with files_read_version, or bring it back with files_restore_version.',
    input: { driveId, itemId, path: itemPath },
    required: ['driveId'],
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'version history', 'versions', 'history', 'previous version', 'undo', 'changes'],
    async run(graph, a) {
      const page = await graph.list({ path: under(item(a), 'versions') });
      return {
        json: {
          value: page.value.map((entry) => ({
            id: entry.id,
            lastModifiedDateTime: entry.lastModifiedDateTime,
            ...(entry.lastModifiedBy?.user?.displayName ? { lastModifiedBy: entry.lastModifiedBy.user.displayName } : {}),
            size: entry.size,
          })),
          ...(page.nextCursor ? { note: 'More versions exist than Graph returned in one page.' } : {}),
        },
      };
    },
  },
  {
    name: 'files_read_version',
    access: 'read',
    title: 'Read an earlier version of a file',
    description: 'The content of one saved version of a file, the way files_read gives the current one. Version ids come from files_list_versions.',
    input: {
      driveId,
      itemId,
      path: itemPath,
      versionId: id('Id of the version, e.g. "3.0", from files_list_versions.'),
      offset: { type: 'integer', minimum: 0, description: 'Character to start from (default 0).' },
      asFile: flag('Return the file itself instead of its text.'),
    },
    required: ['driveId', 'versionId'],
    scopes: READ,
    keywords: ['sharepoint', 'onedrive', 'version history', 'previous version', 'old version', 'compare', 'diff'],
    async run(graph, a) {
      const address = item(a);
      const found = await graph.json({ path: address, query: { $select: 'id,name,file,folder' } });
      if (found.folder) throw new ArgumentError('That is a folder. Folders have no versions.');
      const { bytes, mimeType } = await graph.download({ path: `${address}${p`/versions/${a.versionId}/content`}` });
      return renderFile(bytes, `${found.name ?? 'file'} (version ${a.versionId})`, found.file?.mimeType ?? mimeType, { offset: a.offset, maxChars: graph.maxResponseChars, asFile: a.asFile });
    },
  },

  // --- write --------------------------------------------------------------
  {
    name: 'files_upload',
    access: 'write',
    title: 'Upload a new file',
    description:
      'Creates a file in a folder of a drive, up to 4 MB, from content given in this call. If a file of that name is already there the call fails, unless ifExists says to replace it or to keep both. ' +
      'For a file on your own disk, files_create_upload_session is much faster: the content does not go through a tool argument.',
    input: {
      driveId,
      parentItemId: id('Id of the folder to put it in. Omit for the top of the drive.'),
      filename: name('Name of the new file, with its extension.'),
      ...CONTENT,
      ifExists,
    },
    required: ['driveId', 'filename'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'save', 'create', 'write', 'new document'],
    async run(graph, a) {
      const bytes = contentOf(a);
      const created = await graph.json({
        method: 'PUT',
        path: `${folder(a)}:/${segment(a.filename)}:/content`,
        query: { '@microsoft.graph.conflictBehavior': a.ifExists ?? 'fail' },
        body: bytes,
        contentType: a.contentType ?? (a.content !== undefined ? 'text/plain' : 'application/octet-stream'),
      });
      return done('File uploaded.', shape(created));
    },
  },
  {
    name: 'files_create_upload_session',
    access: 'write',
    title: 'Upload a file from your own shell',
    description:
      'For a file on your own disk, of any size: returns an uploadUrl that your shell sends the bytes to directly (curl), so the content never goes through a tool argument. ' +
      'Much faster than files_upload for anything over a few KB, and for binary files. Your shell must be able to reach the SharePoint or OneDrive host. ' +
      'uploadUrl lets anyone who has it write this one file until it expires: treat it as a password, use it only for this upload, and never log it or put it in a message or file.',
    input: {
      driveId,
      parentItemId: id('Id of the folder to put it in. Omit for the top of the drive.'),
      filename: name('Name of the new file, with its extension.'),
      ifExists,
    },
    required: ['driveId', 'filename'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'upload', 'large', 'big', 'binary', 'curl', 'shell', 'disk', 'local', 'fast', 'session'],
    async run(graph, a) {
      const session = await graph.json({
        method: 'POST',
        path: `${folder(a)}:/${segment(a.filename)}:/createUploadSession`,
        body: { item: { '@microsoft.graph.conflictBehavior': a.ifExists ?? 'fail' } },
      });
      if (typeof session?.uploadUrl !== 'string' || !session.uploadUrl.startsWith('http')) {
        throw new GraphError(502, 'noUploadUrl', 'Microsoft Graph did not return an upload address.');
      }
      return { json: { uploadUrl: session.uploadUrl, expirationDateTime: session.expirationDateTime, howToUpload: UPLOAD_HOW } };
    },
  },
  {
    name: 'files_compose',
    access: 'write',
    title: 'Create a file from parts',
    description:
      'Creates a file in a folder from parts joined in order: text given here and the content of files already in OneDrive or SharePoint, up to 4 MB in all. ' +
      'Use it to reuse a block stored once, such as a shared header, styles or a template, so a call carries only what is new. At most 10 different files a call. ' +
      'A UTF-8 byte order mark at the start of a later file part is left out. If a file of that name is already there the call fails, unless ifExists says otherwise.',
    input: {
      driveId,
      parentItemId: id('Id of the folder to put it in. Omit for the top of the drive.'),
      filename: name('Name of the new file, with its extension.'),
      parts: {
        type: 'array',
        minItems: 1,
        maxItems: 50,
        description: 'The pieces of the file, in order. Each is {"text": "..."} or a file: {"driveId": "...", "itemId": "..."} or {"driveId": "...", "path": "..."}.',
        items: {
          type: 'object',
          properties: {
            text: { type: 'string', minLength: 1, maxLength: MAX_UPLOAD_BYTES, description: 'Text to put here, written as UTF-8.' },
            driveId: id('Drive of a file whose content goes here.'),
            itemId: id('Id of that file.'),
            path: { ...itemPath, description: 'Instead of itemId: the path of that file from the top of its drive.' },
          },
          additionalProperties: false,
        },
      },
      contentType: CONTENT.contentType!,
      ifExists,
    },
    required: ['driveId', 'filename', 'parts'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'upload', 'combine', 'concatenate', 'join', 'merge', 'template', 'reuse', 'shared', 'theme', 'html', 'page', 'assemble'],
    async run(graph, a) {
      const bytes = await compose(graph, a.parts);
      const created = await graph.json({
        method: 'PUT',
        path: `${folder(a)}:/${segment(a.filename)}:/content`,
        query: { '@microsoft.graph.conflictBehavior': a.ifExists ?? 'fail' },
        body: bytes,
        contentType: a.contentType ?? (a.parts.every((part: Part) => part.text !== undefined) ? 'text/plain' : 'application/octet-stream'),
      });
      return done('File created from its parts.', shape(created));
    },
  },
  {
    name: 'files_update_content',
    access: 'write',
    title: 'Replace a file\'s content',
    description: 'Overwrites an existing file with new content, up to 4 MB. Libraries with version history keep the previous version.',
    input: { driveId, itemId: id('Id of the file to overwrite.'), ...CONTENT },
    required: ['driveId', 'itemId'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'save', 'overwrite', 'edit', 'write'],
    async run(graph, a) {
      const bytes = contentOf(a);
      const address = item({ driveId: a.driveId, itemId: a.itemId });
      const found = await graph.json({ path: address, query: { $select: 'id,folder' } });
      if (found.folder) throw new ArgumentError('That is a folder, not a file.');
      const updated = await graph.json({
        method: 'PUT',
        path: `${address}/content`,
        body: bytes,
        contentType: a.contentType ?? (a.content !== undefined ? 'text/plain' : 'application/octet-stream'),
      });
      return done('File content replaced.', shape(updated));
    },
  },
  {
    name: 'files_create_folder',
    access: 'write',
    title: 'Create a folder',
    description: 'Creates a folder inside another folder of a drive. Fails if something of that name is already there.',
    input: { driveId, parentItemId: id('Id of the folder to create it in. Omit for the top of the drive.'), name: name('Name of the new folder.') },
    required: ['driveId', 'name'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'directory', 'new folder'],
    async run(graph, a) {
      const created = await graph.json({
        method: 'POST',
        path: `${item({ driveId: a.driveId, itemId: a.parentItemId }, 'root')}/children`,
        body: { name: a.name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' },
      });
      return done('Folder created.', shape(created));
    },
  },
  {
    name: 'files_move',
    access: 'write',
    title: 'Move or rename a file or folder',
    description: 'Moves an item to another folder of the same drive, renames it, or both. To move between drives, copy it with files_copy, check the copy, then delete the original.',
    input: {
      driveId,
      itemId: id('Id of the file or folder.'),
      destinationParentItemId: id('Id of the folder to move it into ("root" for the top of the drive). Omit to rename only.'),
      newName: name('New name. Omit to keep the name.'),
    },
    required: ['driveId', 'itemId'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'rename', 'relocate', 'organize'],
    async run(graph, a) {
      if (!a.destinationParentItemId && !a.newName) throw new ArgumentError('Give "destinationParentItemId", "newName" or both.');
      let parentReference: Record<string, unknown> | undefined;
      if (a.destinationParentItemId) {
        // Graph wants the folder's real id, so "root" is looked up.
        const parent = a.destinationParentItemId.toLowerCase() === 'root' ? (await graph.json({ path: `${drive(a.driveId)}/root`, query: { $select: 'id' } })).id : a.destinationParentItemId;
        parentReference = { id: parent };
      }
      const moved = await graph.json({
        method: 'PATCH',
        path: item({ driveId: a.driveId, itemId: a.itemId }),
        body: { ...(parentReference ? { parentReference } : {}), ...(a.newName ? { name: a.newName } : {}), '@microsoft.graph.conflictBehavior': 'fail' },
      });
      return done('Done.', shape(moved));
    },
  },
  {
    name: 'files_copy',
    access: 'write',
    title: 'Copy a file or folder',
    description:
      'Copies an item into another folder, in the same drive or another one. Microsoft 365 copies in the background: this waits up to 20 seconds and says whether it finished. Fails if the name is taken there.',
    input: {
      driveId,
      itemId: id('Id of the file or folder to copy.'),
      destinationDriveId: id('Id of the drive to copy into. Omit for the same drive.'),
      destinationParentItemId: id('Id of the folder to copy into ("root" for the top of the drive).'),
      newName: name('Name for the copy. Omit to keep the name.'),
    },
    required: ['driveId', 'itemId', 'destinationParentItemId'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'duplicate', 'clone'],
    async run(graph, a) {
      const targetDrive = a.destinationDriveId ?? a.driveId;
      const root = a.destinationParentItemId.toLowerCase() === 'root';
      const parent = await graph.json({ path: root ? `${drive(targetDrive)}/root` : `${drive(targetDrive)}${p`/items/${a.destinationParentItemId}`}`, query: { $select: 'id,parentReference' } });
      const response = await graph.send({
        method: 'POST',
        path: `${item({ driveId: a.driveId, itemId: a.itemId })}/copy`,
        query: { '@microsoft.graph.conflictBehavior': 'fail' },
        body: { parentReference: { driveId: parent.parentReference?.driveId ?? targetDrive, id: parent.id }, ...(a.newName ? { name: a.newName } : {}) },
      });
      const monitor = response.headers.get('Location');
      if (response.status !== 202 || !monitor) {
        const detail = (await response.text()).slice(0, 400);
        throw new ArgumentError(`The copy was not accepted (HTTP ${response.status}). ${detail}`);
      }
      await response.body?.cancel().catch(() => {});
      for (let attempt = 0; attempt < 10; attempt++) {
        await new Promise((resolve) => setTimeout(resolve, 2000));
        const status = await (await graph.fetchLink(monitor)).json().catch(() => undefined) as any;
        if (status?.status === 'completed') return done('Copy finished.', { id: status.resourceId, driveId: targetDrive });
        if (status?.status === 'failed') throw new ArgumentError(`The copy failed: ${String(status.error?.message ?? status.error?.code ?? 'no reason given').slice(0, 300)}`);
      }
      return { json: { ok: true, finished: false, message: 'The copy is still running in Microsoft 365. It will finish on its own: check the destination folder in a little while rather than copying again.' } };
    },
  },

  {
    name: 'files_restore_version',
    access: 'write',
    title: 'Restore an earlier version of a file',
    description:
      'Makes an earlier version of a file the current one. The content it replaces is kept as a version too, so this can be undone the same way.',
    input: { driveId, itemId, path: itemPath, versionId: id('Id of the version to bring back, from files_list_versions.') },
    required: ['driveId', 'versionId'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'version history', 'restore version', 'roll back', 'revert', 'undo'],
    async run(graph, a) {
      await graph.json({ method: 'POST', path: `${item(a)}${p`/versions/${a.versionId}/restoreVersion`}` });
      return done(`Version ${a.versionId} is the current version again.`);
    },
  },

  // --- delete -------------------------------------------------------------
  {
    name: 'files_delete',
    access: 'delete',
    title: 'Delete a file or folder',
    description: 'Moves a file, or a folder and everything in it, to the recycle bin of its drive, where it can be restored for a time.',
    input: { driveId, itemId: id('Id of the file or folder.') },
    required: ['driveId', 'itemId'],
    scopes: WRITE,
    keywords: ['sharepoint', 'onedrive', 'remove', 'trash', 'recycle bin'],
    async run(graph, a) {
      if (a.itemId.toLowerCase() === 'root') throw new ArgumentError('The top of a drive cannot be deleted.');
      await graph.json({ method: 'DELETE', path: item({ driveId: a.driveId, itemId: a.itemId }) });
      return done('Moved to the recycle bin.');
    },
  },
];

export const fileTools: ToolSpec[] = tools.map((tool) => ({ ...tool, profile: 'user', category: 'files' }));
