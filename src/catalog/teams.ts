/** Microsoft Teams as the signed-in person: teams, channels, chats and messages. */
import type { Graph } from '../graph.ts';
import { checkOutboundHtml, htmlToText } from '../html.ts';
import { ArgumentError } from '../schema.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { bodyType, clip, cursor, dateTime, done, id, p, text, top, utc } from './helpers.ts';

const teamId = id('Id of the team, from teams_list_teams.');
const channelId = id('Id of the channel, from teams_list_channels.');
const chatId = id('Id of the chat, from teams_list_chats.');

const MESSAGE_CHARS = 4000;

const mentions: JsonSchema = {
  type: 'array',
  maxItems: 20,
  description:
    'People to @mention. Write "@Name" in the body where the mention goes, with exactly the name given here; a mention whose name is not in the body is put at the start.',
  items: {
    type: 'object',
    properties: {
      userId: { type: 'string', format: 'uuid', description: 'Directory id of the person, from people_search or the members of the chat.' },
      name: { type: 'string', minLength: 1, maxLength: 256, description: 'Their display name.' },
    },
    required: ['userId', 'name'],
    additionalProperties: false,
  },
};

const escape = (value: string) => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** The body of an outgoing Teams message, with @mentions wired in. */
function messageBody(a: { body: string; bodyType?: 'text' | 'html'; mentions?: { userId: string; name: string }[]; subject?: string; importance?: string }): Record<string, unknown> {
  const html = a.bodyType === 'html';
  if (html) checkOutboundHtml(a.body, '"body"');
  const extra = { ...(a.subject ? { subject: a.subject } : {}), ...(a.importance ? { importance: a.importance } : {}) };
  if (!a.mentions?.length) return { body: { contentType: html ? 'html' : 'text', content: a.body }, ...extra };
  // A mention only works in HTML, so plain text is converted first.
  let content = html ? a.body : escape(a.body).replace(/\r?\n/g, '<br>');
  const list = a.mentions.map((mention, index) => {
    const shown = escape(mention.name);
    const tag = `<at id="${index}">${shown}</at>`;
    const marker = `@${shown}`;
    content = content.includes(marker) ? content.replace(marker, tag) : `${tag} ${content}`;
    return { id: index, mentionText: mention.name, mentioned: { user: { id: mention.userId, displayName: mention.name, userIdentityType: 'aadUser' } } };
  });
  return { body: { contentType: 'html', content }, mentions: list, ...extra };
}

function message(entry: any): Record<string, unknown> {
  const from = entry.from?.user?.displayName ?? entry.from?.application?.displayName ?? entry.from?.device?.displayName;
  const content = entry.body?.contentType === 'html' ? htmlToText(String(entry.body?.content ?? '')) : String(entry.body?.content ?? '');
  return {
    id: entry.id,
    ...(entry.replyToId ? { replyToId: entry.replyToId } : {}),
    sent: entry.createdDateTime,
    ...(entry.lastEditedDateTime ? { edited: entry.lastEditedDateTime } : {}),
    ...(entry.deletedDateTime ? { deleted: entry.deletedDateTime } : {}),
    from,
    ...(entry.from?.user?.id ? { fromUserId: entry.from.user.id } : {}),
    ...(entry.messageType && entry.messageType !== 'message' ? { type: entry.messageType } : {}),
    ...(entry.subject ? { subject: entry.subject } : {}),
    ...(entry.importance && entry.importance !== 'normal' ? { importance: entry.importance } : {}),
    body: clip(content, MESSAGE_CHARS),
    ...(entry.attachments?.length ? { attachments: entry.attachments.map((file: any) => ({ name: file.name, type: file.contentType, ...(file.contentUrl ? { url: file.contentUrl } : {}) })) } : {}),
    ...(entry.reactions?.length ? { reactions: entry.reactions.length } : {}),
    ...(entry.webUrl ? { webUrl: entry.webUrl } : {}),
  };
}

function chat(entry: any, me: string): Record<string, unknown> {
  const members = (entry.members ?? []).map((member: any) => ({ name: member.displayName, userId: member.userId, ...(member.email ? { email: member.email } : {}) }));
  return {
    id: entry.id,
    type: entry.chatType,
    topic: entry.topic ?? (members.filter((member: any) => member.userId !== me).map((member: any) => member.name).join(', ') || undefined),
    ...(members.length ? { members } : {}),
    ...(entry.lastMessagePreview
      ? {
          lastMessage: {
            sent: entry.lastMessagePreview.createdDateTime,
            from: entry.lastMessagePreview.from?.user?.displayName,
            preview: clip(htmlToText(String(entry.lastMessagePreview.body?.content ?? '')), 300),
          },
        }
      : {}),
    updated: entry.lastUpdatedDateTime,
    webUrl: entry.webUrl,
  };
}

const outgoing = {
  body: text('The message.', 28000),
  bodyType,
  mentions,
};

const tools: Omit<ToolSpec, 'profile' | 'category'>[] = [
  {
    name: 'teams_list_teams',
    access: 'read',
    title: 'List your teams',
    description: 'The teams you belong to, with their ids.',
    input: {},
    scopes: ['Team.ReadBasic.All'],
    keywords: ['microsoft teams', 'joined', 'membership'],
    async run(graph) {
      return { json: await graph.list({ path: '/me/joinedTeams', query: { $select: 'id,displayName,description' } }) };
    },
  },
  {
    name: 'teams_list_channels',
    access: 'read',
    title: 'List the channels of a team',
    description: 'The channels of a team you belong to, with their ids.',
    input: { teamId },
    required: ['teamId'],
    scopes: ['Channel.ReadBasic.All'],
    keywords: ['microsoft teams', 'channel'],
    async run(graph, a) {
      return { json: await graph.list({ path: p`/teams/${a.teamId}/channels`, query: { $select: 'id,displayName,description,membershipType,webUrl' } }) };
    },
  },
  {
    name: 'teams_list_channel_messages',
    access: 'read',
    title: 'Read a channel',
    description: 'The newest posts in a channel, or with messageId the replies to one post. Bodies come as text.',
    input: { teamId, channelId, messageId: id('Id of a post, to read its replies instead of the channel.'), top: top(20, 50), cursor },
    required: ['teamId', 'channelId'],
    scopes: ['ChannelMessage.Read.All'],
    keywords: ['microsoft teams', 'posts', 'thread', 'replies', 'conversation', 'history'],
    async run(graph, a) {
      const base = p`/teams/${a.teamId}/channels/${a.channelId}/messages`;
      const page = await graph.list({ path: a.messageId ? `${base}${p`/${a.messageId}/replies`}` : base, query: { $top: a.top ?? 20 }, cursor: a.cursor });
      return { json: { ...page, value: page.value.map(message) } };
    },
  },
  {
    name: 'teams_list_chats',
    access: 'read',
    title: 'List your chats',
    description: 'Your one-to-one, group and meeting chats, most recently active first, with who is in each and the last message.',
    input: {
      topic: text('Only chats whose topic contains this. One-to-one chats have no topic: find those by member.', 200),
      top: top(20, 50),
      cursor,
    },
    scopes: ['Chat.Read'],
    keywords: ['microsoft teams', 'conversations', 'direct messages', 'dm', 'group chat'],
    async run(graph, a) {
      const page = await graph.list({
        path: '/me/chats',
        query: {
          $expand: 'members,lastMessagePreview',
          $orderby: 'lastMessagePreview/createdDateTime desc',
          $top: a.top ?? 20,
          $filter: a.topic ? `contains(topic, '${String(a.topic).replace(/'/g, "''")}')` : undefined,
        },
        cursor: a.cursor,
      });
      return { json: { ...page, value: page.value.map((entry) => chat(entry, graph.session.user.id)) } };
    },
  },
  {
    name: 'teams_list_chat_messages',
    access: 'read',
    title: 'Read a chat',
    description: 'The messages of one chat, newest first. Bodies come as text.',
    input: {
      chatId,
      after: dateTime('Only messages sent after this.'),
      before: dateTime('Only messages sent before this.'),
      top: top(20, 50),
      cursor,
    },
    required: ['chatId'],
    scopes: ['Chat.Read'],
    keywords: ['microsoft teams', 'conversation', 'history', 'direct messages'],
    async run(graph, a) {
      const range = [a.after ? `createdDateTime gt ${utc(a.after)}` : undefined, a.before ? `createdDateTime lt ${utc(a.before)}` : undefined].filter(Boolean).join(' and ');
      const page = await graph.list({
        path: p`/chats/${a.chatId}/messages`,
        // Graph takes a date filter on chat messages only together with the matching order.
        query: { $top: a.top ?? 20, ...(range ? { $filter: range, $orderby: 'createdDateTime desc' } : {}) },
        cursor: a.cursor,
      });
      return { json: { ...page, value: page.value.map(message) } };
    },
  },
  {
    name: 'teams_search_messages',
    access: 'read',
    title: 'Search Teams messages',
    description: 'Searches the chat and channel messages you can see. More results: pass nextOffset as "offset".',
    input: {
      query: text('Words to look for. Search syntax such as from:name or sent>=2026-01-01 works too.', 500),
      top: top(15, 25),
      offset: { type: 'integer', minimum: 0, maximum: 1000, description: 'How many results to skip (default 0).' },
    },
    required: ['query'],
    scopes: ['Chat.Read', 'ChannelMessage.Read.All'],
    keywords: ['microsoft teams', 'find', 'chat', 'channel', 'conversation'],
    async run(graph, a) {
      const from = a.offset ?? 0;
      const { data } = await graph.call({
        method: 'POST',
        path: '/search/query',
        body: { requests: [{ entityTypes: ['chatMessage'], query: { queryString: a.query }, from, size: a.top ?? 15 }] },
      });
      const container = data?.value?.[0]?.hitsContainers?.[0] ?? {};
      const value = (container.hits ?? []).map((hit: any) => {
        const found = hit.resource ?? {};
        return {
          id: found.id,
          ...(found.chatId ? { chatId: found.chatId } : {}),
          ...(found.channelIdentity?.teamId ? { teamId: found.channelIdentity.teamId, channelId: found.channelIdentity.channelId } : {}),
          sent: found.createdDateTime,
          from: found.from?.emailAddress?.name ?? found.from?.user?.displayName,
          summary: String(hit.summary ?? '').replace(/<\/?c\d>|<ddd\/>/g, ''),
          webUrl: found.webLink ?? found.webUrl,
        };
      });
      return { json: { value, total: container.total, ...(container.moreResultsAvailable ? { nextOffset: from + value.length } : {}) } };
    },
  },

  // --- write --------------------------------------------------------------
  {
    name: 'teams_create_chat',
    access: 'write',
    title: 'Start a chat',
    description:
      'Opens a chat with one person, or a group chat with several. A one-to-one chat that already exists is returned rather than created again. Nothing is sent: use teams_send_chat_message.',
    input: {
      members: { type: 'array', minItems: 1, maxItems: 50, items: { type: 'string', minLength: 3, maxLength: 320 }, description: 'The other people: their sign-in addresses or directory ids. You are added yourself.' },
      topic: text('Name of the chat. Group chats only.', 250),
    },
    required: ['members'],
    scopes: ['Chat.Create'],
    keywords: ['microsoft teams', 'new chat', 'group chat', 'direct message', 'dm'],
    async run(graph, a) {
      const others = [...new Set((a.members as string[]).map((member) => member.trim()))].filter((member) => member.toLowerCase() !== graph.session.user.id.toLowerCase() && member.toLowerCase() !== graph.session.user.upn.toLowerCase());
      if (!others.length) throw new ArgumentError('"members" must name at least one person other than you.');
      const group = others.length > 1;
      if (a.topic && !group) throw new ArgumentError('"topic" is for group chats only.');
      const member = (who: string) => ({ '@odata.type': '#microsoft.graph.aadUserConversationMember', roles: ['owner'], 'user@odata.bind': graph.reference(p`/users/${who}`) });
      const created = await graph.json({
        method: 'POST',
        path: '/chats',
        body: { chatType: group ? 'group' : 'oneOnOne', ...(a.topic ? { topic: a.topic } : {}), members: [member(graph.session.user.id), ...others.map(member)] },
      });
      return done('Chat ready.', { id: created.id, type: created.chatType, ...(created.webUrl ? { webUrl: created.webUrl } : {}) });
    },
  },

  // --- send ---------------------------------------------------------------
  {
    name: 'teams_send_chat_message',
    access: 'send',
    title: 'Send a chat message',
    description: 'Sends a message as you into a chat. Everyone in the chat sees it at once and it cannot be unsent from here.',
    input: { chatId, ...outgoing },
    required: ['chatId', 'body'],
    scopes: ['ChatMessage.Send'],
    keywords: ['microsoft teams', 'post', 'message', 'direct message', 'dm', 'reply'],
    async run(graph, a) {
      const sent = await graph.json({ method: 'POST', path: p`/chats/${a.chatId}/messages`, body: messageBody(a) });
      return done('Message sent.', { id: sent.id, ...(sent.webUrl ? { webUrl: sent.webUrl } : {}) });
    },
  },
  {
    name: 'teams_send_channel_message',
    access: 'send',
    title: 'Post to a channel',
    description: 'Starts a new post as you in a channel. Everyone in the channel can see it. To answer an existing post use teams_reply_to_channel_message.',
    input: {
      teamId,
      channelId,
      subject: text('Headline of the post.', 250),
      ...outgoing,
      importance: { type: 'string', enum: ['normal', 'high', 'urgent'], description: 'Default normal.' },
    },
    required: ['teamId', 'channelId', 'body'],
    scopes: ['ChannelMessage.Send'],
    keywords: ['microsoft teams', 'post', 'announce', 'message'],
    async run(graph, a) {
      const sent = await graph.json({ method: 'POST', path: p`/teams/${a.teamId}/channels/${a.channelId}/messages`, body: messageBody(a) });
      return done('Posted.', { id: sent.id, ...(sent.webUrl ? { webUrl: sent.webUrl } : {}) });
    },
  },
  {
    name: 'teams_reply_to_channel_message',
    access: 'send',
    title: 'Reply to a channel post',
    description: 'Replies as you under a post in a channel.',
    input: { teamId, channelId, messageId: id('Id of the post to reply under, from teams_list_channel_messages.'), ...outgoing },
    required: ['teamId', 'channelId', 'messageId', 'body'],
    scopes: ['ChannelMessage.Send'],
    keywords: ['microsoft teams', 'thread', 'answer', 'respond'],
    async run(graph, a) {
      const sent = await graph.json({ method: 'POST', path: p`/teams/${a.teamId}/channels/${a.channelId}/messages/${a.messageId}/replies`, body: messageBody(a) });
      return done('Reply posted.', { id: sent.id, ...(sent.webUrl ? { webUrl: sent.webUrl } : {}) });
    },
  },
];

export const teamsTools: ToolSpec[] = tools.map((tool) => ({ ...tool, profile: 'user', category: 'teams' }));
