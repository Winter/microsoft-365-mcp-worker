import type { Graph } from './graph.ts';

/**
 * The two faces of this server. Each is its own MCP endpoint, signed in through its own Microsoft
 * Entra app registration, so a token issued for one can never carry the other's Graph permissions.
 */
export type Profile = 'user' | 'admin';

export const PROFILES: readonly Profile[] = ['user', 'admin'];

export const PROFILE_INFO: Record<Profile, { title: string; path: string; about: string }> = {
  user: {
    title: 'Microsoft 365',
    path: '/mcp',
    about: 'Your own mail, calendar, files and Teams.',
  },
  admin: {
    title: 'Microsoft 365 Admin',
    path: '/admin/mcp',
    about: 'Tenant administration: users, groups, devices, sign-in logs, security.',
  },
};

/** Risk class of a tool. Every tool has exactly one. */
export type Access = 'read' | 'write' | 'send' | 'delete' | 'execute';

export const ACCESS_CLASSES: readonly Access[] = ['read', 'write', 'send', 'delete', 'execute'];

export const ACCESS_DESCRIPTIONS: Record<Access, string> = {
  read: 'Look things up. Changes nothing.',
  write: 'Create and change things: drafts, events, files, folders, rules; for administrators, users, groups and licences.',
  send: 'Send as you: mail, Teams messages, replies to meeting invitations.',
  delete: 'Remove things: move mail to Deleted Items, files to the recycle bin; for administrators, delete users and groups.',
  execute: 'Act on accounts and devices: revoke sessions, block sign-in, reset passwords, assign roles, lock, retire or wipe devices.',
};

/** A feature a connection can be granted: one access class in one category, e.g. "mail.read". */
export type Feature = `${string}.${Access}`;

export function featureOf(tool: Pick<Tool, 'category' | 'access'>): Feature {
  return `${tool.category}.${tool.access}`;
}

export type JsonSchema = { [key: string]: any };

/** What a tool hands back. The MCP layer fits it into the response budget. */
export type ToolResult =
  | { json: unknown; note?: string }
  | { text: string; blob?: { base64: string; mimeType: string; name: string } };

export interface Tool {
  /** MCP tool name, and the key used in permissions.json. */
  name: string;
  profile: Profile;
  category: string;
  access: Access;
  title: string;
  description: string;
  /** JSON Schema properties of the arguments. */
  input: Record<string, JsonSchema>;
  required?: string[];
  /**
   * Microsoft Graph delegated permissions the call needs. Used to tell the operator what to add
   * to the Entra app, and the assistant why a call was refused. Graph itself is the enforcer.
   */
  scopes: string[];
  /** Extra words the tool search matches on. Search only; no effect on permissions. */
  keywords?: string[];
  run(graph: Graph, args: any): Promise<ToolResult>;
}

export interface CategoryInfo {
  profile: Profile;
  name: string;
  title: string;
  description: string;
}
