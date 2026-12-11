/** Pieces the tool definitions share: argument schemas, Graph shapes and small utilities. */
import { p, quote, searchPhrase, type Graph, type GraphRequest } from '../graph.ts';
import { ArgumentError } from '../schema.ts';
import type { Access, JsonSchema, Profile, ToolSpec, ToolResult } from '../types.ts';

export const id = (description: string): JsonSchema => ({ type: 'string', minLength: 1, maxLength: 1024, description });
export const text = (description: string, maxLength = 1000): JsonSchema => ({ type: 'string', minLength: 1, maxLength, description });
export const flag = (description: string): JsonSchema => ({ type: 'boolean', description });
export const dateTime = (description: string): JsonSchema => ({ type: 'string', format: 'date-time', description: `${description} ISO 8601, e.g. 2026-03-15 or 2026-03-15T09:00:00Z.` });
export const top = (fallback: number, max: number): JsonSchema => ({ type: 'integer', minimum: 1, maximum: max, description: `How many to return (default ${fallback}, at most ${max}).` });
export const cursor: JsonSchema = {
  type: 'string',
  maxLength: 6000,
  description: 'nextCursor from the previous page, passed back unchanged with the same other arguments. Omit on the first call.',
};
export const emails = (description: string, maxItems = 50): JsonSchema => ({ type: 'array', maxItems, items: { type: 'string', format: 'email' }, description });
export const bodyType: JsonSchema = {
  type: 'string',
  enum: ['text', 'html'],
  description:
    'How "body" is written (default text). Use html for anything with paragraphs, lists or links. Only simple formatting tags are accepted: images, styles and scripts are refused.',
};
export const timeZone: JsonSchema = {
  type: 'string',
  minLength: 1,
  maxLength: 100,
  description: 'Time zone for the times in the answer, as an IANA or Windows name, e.g. Europe/London or "Pacific Standard Time". Default UTC.',
};
export const zonedTime = (description: string): JsonSchema => ({
  type: 'object',
  description,
  properties: {
    dateTime: { type: 'string', pattern: '^\\d{4}-\\d{2}-\\d{2}T\\d{2}:\\d{2}(:\\d{2}(\\.\\d{1,7})?)?$', description: 'Local time with no offset, e.g. 2026-03-15T14:30:00.' },
    timeZone: { type: 'string', minLength: 1, maxLength: 100, description: 'IANA or Windows time zone name, e.g. America/New_York.' },
  },
  required: ['dateTime', 'timeZone'],
  additionalProperties: false,
});

/** The answer of a tool that changed something and has nothing else to report. */
export const done = (message: string, extra: Record<string, unknown> = {}): ToolResult => ({ json: { ok: true, message, ...extra } });

export function recipients(list: string[] | undefined): { emailAddress: { address: string } }[] | undefined {
  return list?.map((address) => ({ emailAddress: { address } }));
}

/** "Name <address>" for a Graph recipient, or just the address. */
export function person(entry: any): string | undefined {
  const address = entry?.emailAddress?.address;
  const name = entry?.emailAddress?.name;
  if (!address && !name) return undefined;
  return name && address && name !== address ? `${name} <${address}>` : (address ?? name);
}

/** Turns a date or date-time argument into the UTC form Graph filters take. */
export function utc(value: string): string {
  return new Date(value).toISOString().replace(/\.\d{3}Z$/, 'Z');
}

/** Runs `work` over `items`, a few at a time: Graph allows only a handful of calls to one mailbox at once. */
export async function each<T, R>(items: readonly T[], work: (item: T) => Promise<R>, concurrency = 3): Promise<R[]> {
  const results = new Array<R>(items.length);
  let next = 0;
  const lane = async () => {
    for (;;) {
      const index = next++;
      if (index >= items.length) return;
      results[index] = await work(items[index]!);
    }
  };
  await Promise.all(Array.from({ length: Math.min(concurrency, items.length) }, lane));
  return results;
}

/** One outcome per item, for tools that act on several things: a failure on one does not hide the others. */
export async function outcomes<T extends string>(graph: Graph, items: readonly T[], work: (item: T) => Promise<Record<string, unknown> | void>): Promise<ToolResult> {
  const results = await each(items, async (item) => {
    try {
      return { id: item, ok: true, ...((await work(item)) ?? {}) };
    } catch (error) {
      if (error instanceof ArgumentError) return { id: item, ok: false, error: error.message };
      const failure = error as { status?: number; code?: string; message?: string };
      if (typeof failure.status !== 'number') throw error;
      return { id: item, ok: false, error: `HTTP ${failure.status}${failure.code ? ` ${failure.code}` : ''}: ${failure.message ?? ''}`.trim() };
    }
  });
  const failed = results.filter((result) => !result.ok).length;
  return { json: { succeeded: results.length - failed, failed, results } };
}

/** Shortens a long text field, saying so. */
export function clip(value: unknown, maxChars: number): string {
  const content = typeof value === 'string' ? value : '';
  return content.length > maxChars ? `${content.slice(0, maxChars)}\n[Cut: ${content.length - maxChars} more characters.]` : content;
}

// --- directory-style tools (admin) ------------------------------------------

const PROPERTY = '^[A-Za-z][A-Za-z0-9_/]{0,80}$';

export interface ListSpec {
  name: string;
  profile?: Profile;
  category: string;
  access?: Access;
  title: string;
  description: string;
  /** Fixed path of the collection. */
  path: string;
  scopes: string[];
  /** Properties returned unless the caller asks for others. */
  select?: string[];
  /** Properties "search" looks in. Without it the tool takes no search. */
  searchIn?: string[];
  /** Directory collections need Graph's advanced query mode for search, counts and some filters. */
  advanced?: boolean;
  orderby?: string;
  expand?: string;
  beta?: boolean;
  defaultTop?: number;
  maxTop?: number;
  filterHelp?: string;
  /** Collections that reject $top (a few do). */
  noTop?: boolean;
  noFilter?: boolean;
  keywords?: string[];
}

/** A read tool over one Graph collection: search, filter, choose fields, page. */
export function listTool(spec: ListSpec): ToolSpec {
  const defaultTop = spec.defaultTop ?? 25;
  const maxTop = spec.maxTop ?? 100;
  const input: Record<string, JsonSchema> = {};
  if (spec.searchIn) input.search = text(`Words to look for in ${spec.searchIn.join(', ')}.`, 200);
  if (!spec.noFilter) {
    input.filter = text(`An OData $filter expression.${spec.filterHelp ? ` ${spec.filterHelp}` : ''}`, 2000);
  }
  if (spec.select) {
    input.select = {
      type: 'array',
      maxItems: 40,
      items: { type: 'string', pattern: PROPERTY },
      description: `Properties to return instead of the default (${spec.select.join(', ')}).`,
    };
  }
  if (!spec.noTop) input.top = top(defaultTop, maxTop);
  input.cursor = cursor;
  return {
    name: spec.name,
    profile: spec.profile ?? 'admin',
    category: spec.category,
    access: spec.access ?? 'read',
    title: spec.title,
    description: `${spec.description} Returns { value, nextCursor? }.`,
    input,
    scopes: spec.scopes,
    keywords: spec.keywords,
    async run(graph, args) {
      const query: GraphRequest['query'] = {
        $select: (args.select as string[] | undefined)?.join(',') ?? spec.select?.join(','),
        $filter: args.filter,
        $search: args.search && spec.searchIn ? spec.searchIn.map((field) => searchPhrase(`${field}:${args.search}`)).join(' OR ') : undefined,
        $top: spec.noTop ? undefined : (args.top ?? defaultTop),
        // Graph refuses $orderby together with $search on directory collections.
        $orderby: args.search ? undefined : spec.orderby,
        $expand: spec.expand,
        $count: spec.advanced ? 'true' : undefined,
      };
      const page = await graph.list({
        path: spec.path,
        query,
        cursor: args.cursor,
        beta: spec.beta,
        headers: spec.advanced ? { ConsistencyLevel: 'eventual' } : undefined,
      });
      return { json: page };
    },
  };
}

export interface GetSpec {
  name: string;
  profile?: Profile;
  category: string;
  title: string;
  description: string;
  /** Name and description of the one identifying argument. */
  idName: string;
  idDescription: string;
  path: (value: string) => string;
  scopes: string[];
  select?: string[];
  expand?: string;
  beta?: boolean;
  keywords?: string[];
}

/** A read tool for one Graph object by its identifier. */
export function getTool(spec: GetSpec): ToolSpec {
  const input: Record<string, JsonSchema> = { [spec.idName]: id(spec.idDescription) };
  if (spec.select) {
    input.select = { type: 'array', maxItems: 40, items: { type: 'string', pattern: PROPERTY }, description: 'Properties to return instead of the default set.' };
  }
  return {
    name: spec.name,
    profile: spec.profile ?? 'admin',
    category: spec.category,
    access: 'read',
    title: spec.title,
    description: spec.description,
    input,
    required: [spec.idName],
    scopes: spec.scopes,
    keywords: spec.keywords,
    async run(graph, args) {
      return {
        json: await graph.json({
          path: spec.path(args[spec.idName]),
          query: { $select: (args.select as string[] | undefined)?.join(',') ?? spec.select?.join(','), $expand: spec.expand },
          beta: spec.beta,
        }),
      };
    },
  };
}

export { p, quote, searchPhrase };
