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
  delete: 'Remove things: move mail to Deleted Items, files to the recycle bin, take links off a site menu; for administrators, delete users and groups.',
  execute: 'Act on accounts and devices: revoke sessions, block sign-in, reset passwords, assign roles, lock, retire or wipe devices.',
};

/**
 * How much harm one call could do if the assistant makes it by mistake, or because something it
 * read talked it into it. Independent of the access class: two "write" tools can differ a lot.
 */
export type Risk = 'low' | 'medium' | 'high' | 'critical';

export const RISK_LEVELS: readonly Risk[] = ['low', 'medium', 'high', 'critical'];

export const RISK_DESCRIPTIONS: Record<Risk, string> = {
  low: 'Little harm even if misused: reads settings, structure or what everyone in the organization can see, or makes a small change only you notice and can undo at once.',
  medium:
    'Misuse exposes confidential information to the assistant, or causes disruption you or an administrator can undo: reading mail, files, chats, logs or personal data; filing, editing, moving or trashing things; signing someone out.',
  high: "Misuse reaches other people or is slow or impossible to undo: sending as you, rules and replies that keep acting on their own, deleting shared files, changing other people's accounts, groups, licences, devices or security status.",
  critical: 'Misuse can hand over control of an account or administrator power, switch off a protection, or destroy data beyond recovery.',
};

/** True when `risk` is at least `floor`. */
export function atLeast(risk: Risk, floor: Risk): boolean {
  return RISK_LEVELS.indexOf(risk) >= RISK_LEVELS.indexOf(floor);
}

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
  /** See RISK_DESCRIPTIONS. Set from src/catalog/risk.ts, so every rating can be reviewed in one place. */
  risk: Risk;
  /** Why the rating is high or critical. */
  riskNote?: string;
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
  /**
   * SharePoint delegated permissions (on the "SharePoint" API, not Graph) the call needs, for
   * tools that use SharePoint's own REST API. SharePoint itself is the enforcer.
   */
  sharePointScopes?: string[];
  /** Extra words the tool search matches on. Search only; no effect on permissions. */
  keywords?: string[];
  run(graph: Graph, args: any): Promise<ToolResult>;
}

/** A tool as its catalogue file defines it, before its risk rating is attached. */
export type ToolSpec = Omit<Tool, 'risk' | 'riskNote'>;

export interface CategoryInfo {
  profile: Profile;
  name: string;
  title: string;
  description: string;
}
