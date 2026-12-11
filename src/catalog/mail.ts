/** Outlook mail for the signed-in person: search and read, drafts, sending, filing and soft delete. */
import { renderFile } from '../extract.ts';
import { fromBase64, type Graph } from '../graph.ts';
import { itemBody, type BodyInput } from '../html.ts';
import { ArgumentError } from '../schema.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { bodyType, clip, cursor, dateTime, done, emails, flag, id, outcomes, p, person, quote, recipients, searchPhrase, text, top, utc } from './helpers.ts';

const READ = ['Mail.Read'];
const WRITE = ['Mail.ReadWrite'];
const SEND = ['Mail.Send'];
const SETTINGS_READ = ['MailboxSettings.Read'];
const SETTINGS_WRITE = ['MailboxSettings.ReadWrite'];

const mailbox: JsonSchema = {
  type: 'string',
  format: 'email',
  description: 'Address of a shared mailbox, or of someone who gave you access to theirs. Omit for your own. Needs the Mail.Read.Shared permission.',
};
const messageId = id('Id of the message, from mail_search.');
const WELL_KNOWN_FOLDERS = new Set(['inbox', 'sentitems', 'drafts', 'deleteditems', 'archive', 'junkemail', 'outbox', 'recoverableitemsdeletions']);
const TRASH_FOLDERS = new Set(['deleteditems', 'junkemail', 'recoverableitemsdeletions']);
const folder = (description: string): JsonSchema => ({
  type: 'string',
  minLength: 1,
  maxLength: 512,
  description: `${description} A folder id from mail_list_folders, or one of: Inbox, Sent Items, Drafts, Deleted Items, Archive, Junk Email.`,
});

const SUMMARY = 'id,subject,from,toRecipients,receivedDateTime,sentDateTime,isRead,isDraft,hasAttachments,importance,conversationId,parentFolderId,categories,flag,bodyPreview,webLink';

/** A folder argument as Graph takes it: a well-known name ("sentitems") or the id as given. */
function folderRef(value: string): string {
  const name = value.toLowerCase().replace(/[\s_-]/g, '');
  return WELL_KNOWN_FOLDERS.has(name) ? name : value;
}

function box(args: { mailbox?: string }): string {
  return args.mailbox ? p`/users/${args.mailbox}` : '/me';
}

function summary(message: any): Record<string, unknown> {
  return {
    id: message.id,
    subject: message.subject,
    from: person(message.from),
    to: (message.toRecipients ?? []).map(person),
    received: message.receivedDateTime,
    ...(message.isDraft ? { isDraft: true } : {}),
    isRead: message.isRead,
    hasAttachments: message.hasAttachments,
    ...(message.importance && message.importance !== 'normal' ? { importance: message.importance } : {}),
    ...(message.categories?.length ? { categories: message.categories } : {}),
    ...(message.flag?.flagStatus && message.flag.flagStatus !== 'notFlagged' ? { flag: message.flag.flagStatus } : {}),
    conversationId: message.conversationId,
    folderId: message.parentFolderId,
    preview: message.bodyPreview,
    webLink: message.webLink,
  };
}

interface Compose extends BodyInput {
  subject?: string;
  to?: string[];
  cc?: string[];
  bcc?: string[];
  importance?: string;
}

const COMPOSE: Record<string, JsonSchema> = {
  subject: { type: 'string', maxLength: 255, description: 'Subject line.' },
  body: { type: 'string', maxLength: 500_000, description: 'The message text.' },
  bodyType,
  to: emails('Recipient addresses.'),
  cc: emails('CC addresses.'),
  bcc: emails('BCC addresses.'),
  importance: { type: 'string', enum: ['low', 'normal', 'high'], description: 'Importance (default normal).' },
};

function message(args: Compose): Record<string, unknown> {
  const total = (args.to?.length ?? 0) + (args.cc?.length ?? 0) + (args.bcc?.length ?? 0);
  if (total > 50) throw new ArgumentError('A message can have at most 50 recipients across to, cc and bcc.');
  if (args.bodyType && args.body === undefined) throw new ArgumentError('"bodyType" needs "body".');
  return {
    ...(args.subject !== undefined ? { subject: args.subject } : {}),
    ...(args.body !== undefined ? { body: itemBody(args) } : {}),
    ...(args.to ? { toRecipients: recipients(args.to) } : {}),
    ...(args.cc ? { ccRecipients: recipients(args.cc) } : {}),
    ...(args.bcc ? { bccRecipients: recipients(args.bcc) } : {}),
    ...(args.importance ? { importance: args.importance } : {}),
  };
}

async function requireDraft(graph: Graph, messageId: string): Promise<void> {
  const found = await graph.json({ path: p`/me/messages/${messageId}`, query: { $select: 'isDraft' } });
  if (!found?.isDraft) throw new ArgumentError('That message is not a draft. This tool only changes drafts.');
}

async function folderIdOf(graph: Graph, name: string): Promise<string> {
  return (await graph.json({ path: p`/me/mailFolders/${name}`, query: { $select: 'id' } })).id;
}

/** Refuses a move into Deleted Items or Junk: filing tools file, the delete tools delete. */
async function filingTarget(graph: Graph, value: string): Promise<string> {
  const target = folderRef(value);
  if (TRASH_FOLDERS.has(target)) throw new ArgumentError('This tool does not move mail to Deleted Items or Junk. Use mail_trash_messages for that.');
  if (!WELL_KNOWN_FOLDERS.has(target) && target === (await folderIdOf(graph, 'deleteditems'))) {
    throw new ArgumentError('This tool does not move mail to Deleted Items. Use mail_trash_messages for that.');
  }
  return target;
}

const CATEGORY_COLORS = [
  'red', 'orange', 'brown', 'yellow', 'green', 'teal', 'olive', 'blue', 'purple', 'cranberry', 'steel', 'darkSteel', 'gray', 'darkGray', 'black',
  'darkRed', 'darkOrange', 'darkBrown', 'darkYellow', 'darkGreen', 'darkTeal', 'darkOlive', 'darkBlue', 'darkPurple', 'darkCranberry',
];
const colorSchema: JsonSchema = { type: 'string', enum: CATEGORY_COLORS, description: 'Colour of the category. Omit for none.' };
const preset = (color: string | undefined): string => (color ? `preset${CATEGORY_COLORS.indexOf(color)}` : 'none');
const colorName = (value: unknown): string | undefined => (typeof value === 'string' && /^preset\d+$/.test(value) ? CATEGORY_COLORS[Number(value.slice(6))] : undefined);

const tools: Omit<ToolSpec, 'profile' | 'category'>[] = [
  // --- read ---------------------------------------------------------------
  {
    name: 'mail_search',
    access: 'read',
    title: 'Search mail',
    description:
      'Search or list Outlook mail, newest first. "query" searches subject, body and attachments and may use Outlook search syntax (subject:budget, hasAttachments:true). ' +
      'Without "query" or "to" it lists a folder (default: every folder) filtered by sender, dates and read state. Returns summaries with a preview: read one with mail_get_message.',
    input: {
      query: text('Words or Outlook search syntax to look for.', 500),
      from: text('Sender address, or with "query" also a name.', 320),
      to: text('Recipient address or name (to, cc or bcc).', 320),
      after: dateTime('Only mail received at or after this.'),
      before: dateTime('Only mail received before this.'),
      folder: folder('Only this folder.'),
      unreadOnly: flag('Only unread mail.'),
      hasAttachments: flag('Only mail with attachments.'),
      mailbox,
      top: top(10, 50),
      cursor,
    },
    scopes: READ,
    keywords: ['email', 'emails', 'inbox', 'outlook', 'message', 'messages', 'find', 'unread', 'latest', 'recent'],
    async run(graph, a) {
      const path = `${box(a)}${a.folder ? p`/mailFolders/${folderRef(a.folder)}` : ''}/messages`;
      const query: Record<string, string | number | undefined> = { $select: SUMMARY, $top: a.top ?? 10 };
      if (a.query || a.to) {
        // Graph does not combine $search with $filter or $orderby, so every condition goes into the search text.
        const terms = [
          a.query,
          a.from ? `from:${searchValue(a.from)}` : undefined,
          a.to ? `recipients:${searchValue(a.to)}` : undefined,
          a.after ? `received>=${utc(a.after).slice(0, 10)}` : undefined,
          a.before ? `received<=${utc(a.before).slice(0, 10)}` : undefined,
          a.unreadOnly ? 'isRead:false' : undefined,
          a.hasAttachments ? 'hasAttachments:true' : undefined,
        ].filter(Boolean);
        query.$search = searchPhrase(terms.join(' '));
      } else {
        // The property sorted on has to come first in the filter, or Graph refuses the pair.
        const filters = [
          `receivedDateTime ge ${a.after ? utc(a.after) : '1900-01-01T00:00:00Z'}`,
          a.before ? `receivedDateTime lt ${utc(a.before)}` : undefined,
          a.from ? `from/emailAddress/address eq ${quote(a.from)}` : undefined,
          a.unreadOnly ? 'isRead eq false' : undefined,
          a.hasAttachments ? 'hasAttachments eq true' : undefined,
        ].filter(Boolean);
        query.$filter = filters.join(' and ');
        query.$orderby = 'receivedDateTime desc';
      }
      const page = await graph.list({ path, query, cursor: a.cursor });
      return { json: { ...page, value: page.value.map(summary) } };
    },
  },
  {
    name: 'mail_get_message',
    access: 'read',
    title: 'Read a message',
    description: 'The full text of one message, its recipients, and the names and ids of its attachments. The body comes back as plain text unless bodyFormat is html.',
    input: {
      messageId,
      bodyFormat: { type: 'string', enum: ['text', 'html'], description: 'text (default) or html.' },
      maxBodyChars: { type: 'integer', minimum: 500, maximum: 200_000, description: 'Cut the body after this many characters (default 30000).' },
      mailbox,
    },
    required: ['messageId'],
    scopes: READ,
    keywords: ['email', 'open', 'body', 'content', 'attachments'],
    async run(graph, a) {
      const found = await graph.json({
        path: `${box(a)}${p`/messages/${a.messageId}`}`,
        query: {
          $select:
            'id,subject,from,sender,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,isRead,isDraft,hasAttachments,importance,conversationId,parentFolderId,categories,flag,body,webLink',
          $expand: 'attachments($select=id,name,contentType,size,isInline)',
        },
        headers: { Prefer: `outlook.body-content-type="${a.bodyFormat ?? 'text'}"` },
      });
      return {
        json: {
          id: found.id,
          subject: found.subject,
          from: person(found.from),
          ...(person(found.sender) !== person(found.from) ? { sender: person(found.sender) } : {}),
          to: (found.toRecipients ?? []).map(person),
          cc: (found.ccRecipients ?? []).map(person),
          ...(found.bccRecipients?.length ? { bcc: found.bccRecipients.map(person) } : {}),
          ...(found.replyTo?.length ? { replyTo: found.replyTo.map(person) } : {}),
          received: found.receivedDateTime,
          sent: found.sentDateTime,
          isRead: found.isRead,
          isDraft: found.isDraft,
          importance: found.importance,
          categories: found.categories,
          flag: found.flag?.flagStatus,
          conversationId: found.conversationId,
          folderId: found.parentFolderId,
          webLink: found.webLink,
          attachments: (found.attachments ?? []).map((item: any) => ({ id: item.id, name: item.name, contentType: item.contentType, size: item.size, ...(item.isInline ? { isInline: true } : {}) })),
          body: clip(found.body?.content, a.maxBodyChars ?? 30_000),
        },
      };
    },
  },
  {
    name: 'mail_list_thread',
    access: 'read',
    title: 'List the messages of a conversation',
    description: 'Every message of one email thread in your mailbox, oldest first, as summaries. Take conversationId from mail_search or mail_get_message.',
    input: { conversationId: id('Conversation id of the thread.') },
    required: ['conversationId'],
    scopes: READ,
    keywords: ['email', 'conversation', 'replies', 'chain'],
    async run(graph, a) {
      const page = await graph.list({ path: '/me/messages', query: { $filter: `conversationId eq ${quote(a.conversationId)}`, $select: SUMMARY, $top: 100 } });
      const value = page.value.map(summary).sort((x, y) => String(x.received).localeCompare(String(y.received)));
      return { json: { ...page, value } };
    },
  },
  {
    name: 'mail_get_attachment',
    access: 'read',
    title: 'Read a mail attachment',
    description:
      'The content of one attachment: text files as text, Word, Excel and PowerPoint files as their extracted text. Set asFile to get the file itself (up to 1 MB). Long text is paged with offset.',
    input: {
      messageId,
      attachmentId: id('Id of the attachment, from mail_get_message.'),
      offset: { type: 'integer', minimum: 0, description: 'Character to start from, for long text (default 0).' },
      asFile: flag('Return the file itself instead of its text.'),
      mailbox,
    },
    required: ['messageId', 'attachmentId'],
    scopes: READ,
    keywords: ['email', 'attached', 'file', 'download', 'pdf', 'document'],
    async run(graph, a) {
      const found = await graph.json({ path: `${box(a)}${p`/messages/${a.messageId}/attachments/${a.attachmentId}`}` });
      if (typeof found?.contentBytes !== 'string') {
        return { json: { name: found?.name, type: found?.['@odata.type'], note: 'This attachment is a link or an embedded item, not a file, so it has no content to read here.' } };
      }
      return renderFile(fromBase64(found.contentBytes, 'The attachment'), found.name ?? 'attachment', found.contentType ?? '', {
        offset: a.offset,
        maxChars: graph.maxResponseChars,
        asFile: a.asFile,
      });
    },
  },
  {
    name: 'mail_list_folders',
    access: 'read',
    title: 'List mail folders',
    description: 'Mail folders with their ids and how many items and unread items each holds. Without parentFolder it lists the top level.',
    input: { parentFolder: folder('List the folders inside this one.'), mailbox, top: top(100, 200), cursor },
    scopes: READ,
    keywords: ['email', 'directory', 'subfolder', 'inbox', 'archive'],
    async run(graph, a) {
      const path = `${box(a)}${a.parentFolder ? p`/mailFolders/${folderRef(a.parentFolder)}/childFolders` : '/mailFolders'}`;
      return { json: await graph.list({ path, query: { $select: 'id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount', $top: a.top ?? 100 }, cursor: a.cursor }) };
    },
  },
  {
    name: 'mail_list_categories',
    access: 'read',
    title: 'List mail categories',
    description: 'The categories (coloured labels) defined in your mailbox. Messages and events are tagged with a category by its name.',
    input: {},
    scopes: SETTINGS_READ,
    keywords: ['labels', 'tags', 'colour', 'color'],
    async run(graph) {
      const page = await graph.list({ path: '/me/outlook/masterCategories' });
      return { json: { value: page.value.map((entry) => ({ id: entry.id, displayName: entry.displayName, color: colorName(entry.color) })) } };
    },
  },
  {
    name: 'mail_list_rules',
    access: 'read',
    title: 'List inbox rules',
    description: 'The rules that run on mail arriving in your Inbox, with their conditions and actions.',
    input: {},
    scopes: SETTINGS_READ,
    keywords: ['filters', 'filter', 'rule', 'automation'],
    async run(graph) {
      return { json: await graph.list({ path: '/me/mailFolders/inbox/messageRules' }) };
    },
  },
  {
    name: 'mail_get_automatic_replies',
    access: 'read',
    title: 'Show automatic replies',
    description: 'Whether your out-of-office replies are on, their schedule and their text.',
    input: {},
    scopes: SETTINGS_READ,
    keywords: ['vacation', 'out of office', 'ooo', 'away', 'autoreply'],
    async run(graph) {
      return { json: await graph.json({ path: '/me/mailboxSettings/automaticRepliesSetting' }) };
    },
  },

  // --- write --------------------------------------------------------------
  {
    name: 'mail_create_draft',
    access: 'write',
    title: 'Create a draft',
    description: 'Saves a new message in your Drafts folder. Nothing is sent. Every field is optional; change it later with mail_update_draft and send it with mail_send_draft.',
    input: COMPOSE,
    scopes: WRITE,
    keywords: ['email', 'compose', 'write', 'new message'],
    async run(graph, a) {
      const created = await graph.json({ method: 'POST', path: '/me/messages', body: message(a) });
      return done('Draft saved. Nothing was sent.', { id: created.id, webLink: created.webLink });
    },
  },
  {
    name: 'mail_create_reply_draft',
    access: 'write',
    title: 'Draft a reply or a forward',
    description:
      'Saves a reply, reply-all or forward of a message in Drafts, threaded with the original and quoting it. Your text goes above the quote. Nothing is sent: send it with mail_send_draft.',
    input: {
      messageId,
      kind: { type: 'string', enum: ['reply', 'replyAll', 'forward'], description: 'reply (default), replyAll or forward.' },
      body: { type: 'string', maxLength: 500_000, description: 'What to say, above the quoted original.' },
      bodyType,
      to: emails('For a forward: who to send it to. For a reply: replaces the recipients.'),
    },
    required: ['messageId'],
    scopes: WRITE,
    keywords: ['email', 'respond', 'answer', 'forward'],
    async run(graph, a) {
      const action = a.kind === 'forward' ? 'createForward' : a.kind === 'replyAll' ? 'createReplyAll' : 'createReply';
      const html = a.bodyType === 'html' ? itemBody(a) : undefined;
      const body: Record<string, unknown> = {};
      if (a.body !== undefined && !html) body.comment = a.body;
      if (a.to) body[a.kind === 'forward' ? 'toRecipients' : 'message'] = a.kind === 'forward' ? recipients(a.to) : { toRecipients: recipients(a.to) };
      const draft = await graph.json({ method: 'POST', path: `${p`/me/messages/${a.messageId}`}/${action}`, body });
      if (html) {
        // Graph only takes plain text here, so formatted text is put above the quote it just wrote.
        const quoted = draft.body?.contentType === 'html' ? String(draft.body.content ?? '') : '';
        const merged = /<body[^>]*>/i.test(quoted) ? quoted.replace(/(<body[^>]*>)/i, `$1${html.content}<br>`) : `${html.content}<br>${quoted}`;
        await graph.json({ method: 'PATCH', path: p`/me/messages/${draft.id}`, body: { body: { contentType: 'html', content: merged } } });
      }
      return done('Draft saved. Nothing was sent.', { id: draft.id, webLink: draft.webLink });
    },
  },
  {
    name: 'mail_update_draft',
    access: 'write',
    title: 'Change a draft',
    description: 'Replaces the given fields of a draft. A field left out stays as it is. Only works on drafts.',
    input: { messageId: id('Id of the draft.'), ...COMPOSE },
    required: ['messageId'],
    scopes: WRITE,
    keywords: ['email', 'edit', 'revise'],
    async run(graph, a) {
      const { messageId: target, ...fields } = a;
      await requireDraft(graph, target);
      const updated = await graph.json({ method: 'PATCH', path: p`/me/messages/${target}`, body: message(fields) });
      return done('Draft updated.', { id: updated.id, webLink: updated.webLink });
    },
  },
  {
    name: 'mail_update_messages',
    access: 'write',
    title: 'File, tag, flag or mark messages',
    description:
      'For up to 10 messages: add or remove categories, mark read or unread, set a follow-up flag, and/or move them to a folder. Moving to Deleted Items or Junk is refused: use mail_trash_messages. Reports the outcome for each message.',
    input: {
      messageIds: { type: 'array', minItems: 1, maxItems: 10, items: id('A message id.'), description: 'The messages to change.' },
      addCategories: { type: 'array', maxItems: 20, items: text('Category name.', 255), description: 'Category names to add.' },
      removeCategories: { type: 'array', maxItems: 20, items: text('Category name.', 255), description: 'Category names to remove.' },
      isRead: flag('Mark read (true) or unread (false).'),
      flag: { type: 'string', enum: ['flagged', 'complete', 'notFlagged'], description: 'Follow-up flag.' },
      moveToFolder: folder('Move the messages here.'),
    },
    required: ['messageIds'],
    scopes: WRITE,
    keywords: ['email', 'label', 'labels', 'tag', 'move', 'archive', 'organize', 'unread', 'categorize', 'file'],
    async run(graph, a) {
      const changesTags = Boolean(a.addCategories?.length || a.removeCategories?.length);
      if (!changesTags && a.isRead === undefined && !a.flag && !a.moveToFolder) throw new ArgumentError('Say what to change: categories, isRead, flag or moveToFolder.');
      const target = a.moveToFolder ? await filingTarget(graph, a.moveToFolder) : undefined;
      return outcomes(graph, a.messageIds as string[], async (item) => {
        const patch: Record<string, unknown> = {};
        if (changesTags) {
          // Read first, so categories applied in Outlook since are kept.
          const current: string[] = (await graph.json({ path: p`/me/messages/${item}`, query: { $select: 'categories' } })).categories ?? [];
          const remove = new Set((a.removeCategories ?? []).map((name: string) => name.toLowerCase()));
          const kept = current.filter((name) => !remove.has(name.toLowerCase()));
          for (const name of a.addCategories ?? []) if (!kept.some((existing) => existing.toLowerCase() === name.toLowerCase())) kept.push(name);
          patch.categories = kept;
        }
        if (a.isRead !== undefined) patch.isRead = a.isRead;
        if (a.flag) patch.flag = { flagStatus: a.flag };
        if (Object.keys(patch).length) await graph.json({ method: 'PATCH', path: p`/me/messages/${item}`, body: patch });
        if (!target) return;
        // A moved message gets a new id.
        const moved = await graph.json({ method: 'POST', path: p`/me/messages/${item}/move`, body: { destinationId: target } });
        return { newId: moved?.id };
      });
    },
  },
  {
    name: 'mail_restore_messages',
    access: 'write',
    title: 'Move messages out of Deleted Items',
    description: 'Moves up to 20 messages back to a folder (default Inbox), for example to undo mail_trash_messages. Use the ids the trash tool returned.',
    input: {
      messageIds: { type: 'array', minItems: 1, maxItems: 20, items: id('A message id.'), description: 'The messages to restore.' },
      folder: folder('Where to put them (default Inbox).'),
    },
    required: ['messageIds'],
    scopes: WRITE,
    keywords: ['email', 'untrash', 'undelete', 'recover', 'undo'],
    async run(graph, a) {
      const target = await filingTarget(graph, a.folder ?? 'inbox');
      return outcomes(graph, a.messageIds as string[], async (item) => {
        const moved = await graph.json({ method: 'POST', path: p`/me/messages/${item}/move`, body: { destinationId: target } });
        return { newId: moved?.id };
      });
    },
  },
  {
    name: 'mail_create_folder',
    access: 'write',
    title: 'Create a mail folder',
    description: 'Creates a mail folder, at the top level or inside another folder.',
    input: { displayName: text('Name of the folder.', 255), parentFolder: folder('Create it inside this folder.') },
    required: ['displayName'],
    scopes: WRITE,
    keywords: ['email', 'directory', 'subfolder', 'new folder'],
    async run(graph, a) {
      const path = a.parentFolder ? p`/me/mailFolders/${folderRef(a.parentFolder)}/childFolders` : '/me/mailFolders';
      const created = await graph.json({ method: 'POST', path, body: { displayName: a.displayName } });
      return done('Folder created.', { id: created.id, displayName: created.displayName });
    },
  },
  {
    name: 'mail_create_category',
    access: 'write',
    title: 'Create a mail category',
    description: 'Adds a category (a coloured label) to your mailbox. Apply it to messages with mail_update_messages.',
    input: { displayName: text('Name of the category. Must be new.', 255), color: colorSchema },
    required: ['displayName'],
    scopes: SETTINGS_WRITE,
    keywords: ['label', 'tag', 'colour', 'color'],
    async run(graph, a) {
      const created = await graph.json({ method: 'POST', path: '/me/outlook/masterCategories', body: { displayName: a.displayName, color: preset(a.color) } });
      return done('Category created.', { id: created.id, displayName: created.displayName });
    },
  },
  {
    name: 'mail_update_category',
    access: 'write',
    title: 'Change a category colour',
    description: 'Changes the colour of a category. Outlook does not allow renaming one.',
    input: { categoryId: id('Id of the category, from mail_list_categories.'), color: colorSchema },
    required: ['categoryId'],
    scopes: SETTINGS_WRITE,
    keywords: ['label', 'tag', 'colour', 'color'],
    async run(graph, a) {
      await graph.json({ method: 'PATCH', path: p`/me/outlook/masterCategories/${a.categoryId}`, body: { color: preset(a.color) } });
      return done('Category updated.');
    },
  },
  {
    name: 'mail_create_rule',
    access: 'write',
    title: 'Create an inbox rule',
    description:
      'Creates a rule that runs on mail arriving in your Inbox. It can move or copy mail to a folder, apply categories, mark it read or set its importance. ' +
      'Rules that forward, redirect or delete mail cannot be created here.',
    input: {
      displayName: text('Name of the rule.', 255),
      conditions: {
        type: 'object',
        description: 'When the rule applies. At least one condition.',
        properties: {
          fromAddresses: emails('Mail from any of these exact addresses.'),
          senderContains: { type: 'array', minItems: 1, maxItems: 20, items: text('Text.', 255), description: 'The sender contains any of these.' },
          subjectContains: { type: 'array', minItems: 1, maxItems: 20, items: text('Text.', 255), description: 'The subject contains any of these.' },
          bodyContains: { type: 'array', minItems: 1, maxItems: 20, items: text('Text.', 255), description: 'The body contains any of these.' },
          hasAttachments: { type: 'boolean', enum: [true], description: 'Only mail with attachments.' },
          importance: { type: 'string', enum: ['low', 'high'], description: 'Only mail of this importance.' },
        },
        additionalProperties: false,
      },
      actions: {
        type: 'object',
        description: 'What the rule does. At least one action.',
        properties: {
          moveToFolder: folder('Move the message here.'),
          copyToFolder: folder('Copy the message here.'),
          assignCategories: { type: 'array', minItems: 1, maxItems: 20, items: text('Category name.', 255), description: 'Apply these categories.' },
          markAsRead: flag('Mark the message read.'),
          markImportance: { type: 'string', enum: ['low', 'normal', 'high'], description: 'Set the importance.' },
          stopProcessingRules: flag('Do not run later rules on the message.'),
        },
        additionalProperties: false,
      },
      isEnabled: flag('Whether the rule is on (default true).'),
    },
    required: ['displayName', 'conditions', 'actions'],
    scopes: SETTINGS_WRITE,
    keywords: ['filter', 'filters', 'automation', 'sort incoming'],
    async run(graph, a) {
      const { fromAddresses, ...conditions } = a.conditions as Record<string, any>;
      if (fromAddresses) conditions.fromAddresses = recipients(fromAddresses);
      if (!Object.keys(conditions).length) throw new ArgumentError('A rule needs at least one condition.');
      for (const texts of [conditions.senderContains, conditions.subjectContains, conditions.bodyContains]) {
        if (texts?.some((entry: string) => entry.trim().length < 2)) throw new ArgumentError('Each "contains" text must be at least 2 characters, or the rule would match nearly everything.');
      }
      const { moveToFolder, copyToFolder, ...actions } = a.actions as Record<string, any>;
      if (moveToFolder) actions.moveToFolder = await filingTarget(graph, moveToFolder);
      if (copyToFolder) actions.copyToFolder = await filingTarget(graph, copyToFolder);
      if (!Object.keys(actions).some((key) => key !== 'stopProcessingRules')) throw new ArgumentError('A rule needs at least one action besides stopProcessingRules.');
      // Rule actions take folder ids, never well-known names.
      for (const key of ['moveToFolder', 'copyToFolder']) {
        if (actions[key] && WELL_KNOWN_FOLDERS.has(actions[key])) actions[key] = await folderIdOf(graph, actions[key]);
      }
      const created = await graph.json({
        method: 'POST',
        path: '/me/mailFolders/inbox/messageRules',
        // A high sequence puts the rule after the ones already there.
        body: { displayName: a.displayName, sequence: 1000, isEnabled: a.isEnabled ?? true, conditions, actions },
      });
      return done('Rule created.', { id: created.id });
    },
  },
  {
    name: 'mail_set_automatic_replies',
    access: 'write',
    title: 'Turn automatic replies on or off',
    description:
      'Sets your out-of-office replies: off, on until turned off, or on between two times (UTC). Replies go to people inside your organization only, unless externalAudience says otherwise.',
    input: {
      status: { type: 'string', enum: ['disabled', 'alwaysEnabled', 'scheduled'], description: 'disabled, alwaysEnabled or scheduled.' },
      internalReplyMessage: text('Reply to people inside your organization. Needed when turning replies on.', 10_000),
      externalReplyMessage: text('Reply to people outside your organization.', 10_000),
      externalAudience: { type: 'string', enum: ['none', 'contactsOnly', 'all'], description: 'Who outside your organization gets a reply (default none).' },
      start: dateTime('When scheduled replies start.'),
      end: dateTime('When scheduled replies end.'),
    },
    required: ['status'],
    scopes: SETTINGS_WRITE,
    keywords: ['vacation', 'out of office', 'ooo', 'away', 'autoreply', 'holiday'],
    async run(graph, a) {
      const setting: Record<string, unknown> = { status: a.status };
      if (a.status !== 'disabled') {
        if (!a.internalReplyMessage) throw new ArgumentError('"internalReplyMessage" is required when turning replies on.');
        const audience = a.externalAudience ?? 'none';
        if (a.externalReplyMessage && audience === 'none') throw new ArgumentError('"externalReplyMessage" needs externalAudience contactsOnly or all.');
        setting.internalReplyMessage = a.internalReplyMessage;
        setting.externalAudience = audience;
        if (a.externalReplyMessage) setting.externalReplyMessage = a.externalReplyMessage;
      }
      if (a.status === 'scheduled') {
        if (!a.start || !a.end) throw new ArgumentError('"start" and "end" are required for scheduled replies.');
        if (Date.parse(a.end) <= Date.parse(a.start)) throw new ArgumentError('"end" must be after "start".');
        setting.scheduledStartDateTime = { dateTime: utc(a.start).replace(/Z$/, ''), timeZone: 'UTC' };
        setting.scheduledEndDateTime = { dateTime: utc(a.end).replace(/Z$/, ''), timeZone: 'UTC' };
      }
      await graph.json({ method: 'PATCH', path: '/me/mailboxSettings', body: { automaticRepliesSetting: setting } });
      return done(a.status === 'disabled' ? 'Automatic replies are off.' : 'Automatic replies are set.');
    },
  },

  // --- send ---------------------------------------------------------------
  {
    name: 'mail_send',
    access: 'send',
    title: 'Send an email',
    description: 'Sends a new email from your mailbox, straight away, and keeps a copy in Sent Items. To let the user review first, use mail_create_draft instead.',
    input: { ...COMPOSE, subject: { type: 'string', minLength: 1, maxLength: 255, description: 'Subject line.' }, body: { type: 'string', minLength: 1, maxLength: 500_000, description: 'The message text.' } },
    required: ['to', 'subject', 'body'],
    scopes: SEND,
    keywords: ['email', 'mail', 'compose', 'write', 'deliver'],
    async run(graph, a) {
      if (!a.to?.length) throw new ArgumentError('"to" needs at least one address.');
      await graph.json({ method: 'POST', path: '/me/sendMail', body: { message: message(a), saveToSentItems: true } });
      return done(`Sent to ${a.to.join(', ')}.`);
    },
  },
  {
    name: 'mail_send_draft',
    access: 'send',
    title: 'Send a draft',
    description: 'Sends a draft from your Drafts folder as it stands, and moves it to Sent Items.',
    input: { messageId: id('Id of the draft.') },
    required: ['messageId'],
    scopes: [...SEND, ...READ],
    keywords: ['email', 'deliver'],
    async run(graph, a) {
      await requireDraft(graph, a.messageId);
      await graph.json({ method: 'POST', path: p`/me/messages/${a.messageId}/send` });
      return done('Draft sent.');
    },
  },
  {
    name: 'mail_reply',
    access: 'send',
    title: 'Reply to a message',
    description: 'Sends a plain-text reply to a message straight away, quoting the original. For formatted text, or to let the user review first, use mail_create_reply_draft.',
    input: { messageId, comment: text('What to say, above the quoted original.', 100_000), replyAll: flag('Reply to everyone on the message (default: the sender only).') },
    required: ['messageId', 'comment'],
    scopes: SEND,
    keywords: ['email', 'respond', 'answer'],
    async run(graph, a) {
      await graph.json({ method: 'POST', path: `${p`/me/messages/${a.messageId}`}/${a.replyAll ? 'replyAll' : 'reply'}`, body: { comment: a.comment } });
      return done(a.replyAll ? 'Reply sent to everyone on the message.' : 'Reply sent.');
    },
  },
  {
    name: 'mail_forward',
    access: 'send',
    title: 'Forward a message',
    description: 'Forwards a message, with its attachments, to the given addresses straight away, with an optional note above it.',
    input: { messageId, to: { ...emails('Who to forward it to.'), minItems: 1 }, comment: text('A note above the forwarded message.', 10_000) },
    required: ['messageId', 'to'],
    scopes: SEND,
    keywords: ['email', 'fwd', 'pass on'],
    async run(graph, a) {
      await graph.json({ method: 'POST', path: p`/me/messages/${a.messageId}/forward`, body: { toRecipients: recipients(a.to), ...(a.comment ? { comment: a.comment } : {}) } });
      return done(`Forwarded to ${a.to.join(', ')}.`);
    },
  },

  // --- delete -------------------------------------------------------------
  {
    name: 'mail_trash_messages',
    access: 'delete',
    title: 'Move messages to Deleted Items',
    description: 'Moves up to 20 messages to Deleted Items. They can be moved back with mail_restore_messages, using the new id reported for each. Nothing is deleted for good.',
    input: { messageIds: { type: 'array', minItems: 1, maxItems: 20, items: id('A message id.'), description: 'The messages to move to Deleted Items.' } },
    required: ['messageIds'],
    scopes: WRITE,
    keywords: ['email', 'delete', 'remove', 'bin', 'trash', 'discard', 'draft'],
    async run(graph, a) {
      return outcomes(graph, a.messageIds as string[], async (item) => {
        const moved = await graph.json({ method: 'POST', path: p`/me/messages/${item}/move`, body: { destinationId: 'deleteditems' } });
        return { newId: moved?.id };
      });
    },
  },
  {
    name: 'mail_trash_thread',
    access: 'delete',
    title: 'Move a conversation to Deleted Items',
    description: 'Moves every message of one email thread in your mailbox to Deleted Items. Refuses threads of more than 40 messages. Nothing is deleted for good.',
    input: { conversationId: id('Conversation id of the thread, from mail_search or mail_get_message.') },
    required: ['conversationId'],
    scopes: WRITE,
    keywords: ['email', 'delete', 'remove', 'bin', 'trash', 'conversation'],
    async run(graph, a) {
      const page = await graph.list({ path: '/me/messages', query: { $filter: `conversationId eq ${quote(a.conversationId)}`, $select: 'id,parentFolderId', $top: 41 } });
      if (page.value.length > 40 || page.nextCursor) throw new ArgumentError('That thread has more than 40 messages, which is more than this tool moves at once.');
      if (!page.value.length) throw new ArgumentError('No messages with that conversation id were found in your mailbox.');
      const trash = await folderIdOf(graph, 'deleteditems');
      const pending = page.value.filter((entry) => entry.parentFolderId !== trash).map((entry) => entry.id as string);
      if (!pending.length) return done('Every message of that thread is already in Deleted Items.');
      return outcomes(graph, pending, async (item) => {
        const moved = await graph.json({ method: 'POST', path: p`/me/messages/${item}/move`, body: { destinationId: 'deleteditems' } });
        return { newId: moved?.id };
      });
    },
  },
  {
    name: 'mail_delete_category',
    access: 'delete',
    title: 'Delete a mail category',
    description: 'Removes a category from your mailbox. Messages keep the name as a tag, without its colour.',
    input: { categoryId: id('Id of the category, from mail_list_categories.') },
    required: ['categoryId'],
    scopes: SETTINGS_WRITE,
    keywords: ['label', 'tag', 'remove'],
    async run(graph, a) {
      await graph.json({ method: 'DELETE', path: p`/me/outlook/masterCategories/${a.categoryId}` });
      return done('Category deleted.');
    },
  },
  {
    name: 'mail_delete_rule',
    access: 'delete',
    title: 'Delete an inbox rule',
    description: 'Deletes one of your inbox rules.',
    input: { ruleId: id('Id of the rule, from mail_list_rules.') },
    required: ['ruleId'],
    scopes: SETTINGS_WRITE,
    keywords: ['filter', 'filters', 'remove'],
    async run(graph, a) {
      await graph.json({ method: 'DELETE', path: p`/me/mailFolders/inbox/messageRules/${a.ruleId}` });
      return done('Rule deleted.');
    },
  },
];

/** A value inside Outlook search syntax: quoted when it has spaces, with quotes removed. */
function searchValue(value: string): string {
  const plain = value.replace(/["()]/g, ' ').trim();
  return /\s/.test(plain) ? `"${plain}"` : plain;
}

export const mailTools: ToolSpec[] = tools.map((tool) => ({ ...tool, profile: 'user', category: 'mail' }));
