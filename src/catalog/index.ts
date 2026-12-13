/** Every tool this server can offer, and the categories they are grouped in. */
import type { CategoryInfo, Tool } from '../types.ts';
import { appAdminTools, groupAdminTools, roleAdminTools, tenantAdminTools, userAdminTools } from './admin-directory.ts';
import { deviceAdminTools, intuneAdminTools } from './admin-devices.ts';
import { auditAdminTools, graphAdminTools, policyAdminTools, reportAdminTools, securityAdminTools, serviceAdminTools } from './admin-security.ts';
import { calendarTools } from './calendar.ts';
import { fileTools } from './files.ts';
import { mailTools } from './mail.ts';
import { peopleTools } from './people.ts';
import { RISK, rate } from './risk.ts';
import { siteContentTools } from './site-content.ts';
import { siteTools } from './sites.ts';
import { teamsTools } from './teams.ts';

/**
 * Category names are unique across both endpoints, so a feature such as "mail.read" or
 * "users.read" can only ever mean one thing.
 */
export const CATEGORIES: readonly CategoryInfo[] = [
  { profile: 'user', name: 'mail', title: 'Outlook mail', description: 'Your mailbox: messages, drafts, folders, categories, inbox rules and automatic replies.' },
  { profile: 'user', name: 'calendar', title: 'Calendar', description: 'Your calendar and those shared with you: events, availability and invitations.' },
  { profile: 'user', name: 'files', title: 'OneDrive and SharePoint', description: 'Files and folders you can open in OneDrive and SharePoint.' },
  { profile: 'user', name: 'sites', title: 'SharePoint sites', description: 'The menu and the lists of the SharePoint sites this server is set up for.' },
  { profile: 'user', name: 'teams', title: 'Teams', description: 'Your teams, channels and chats, and the messages in them.' },
  { profile: 'user', name: 'people', title: 'People', description: 'Your own profile, the people you work with and the company directory.' },

  { profile: 'admin', name: 'users', title: 'Users', description: 'User accounts: profiles, licences, sign-in methods, sign-in state and passwords.' },
  { profile: 'admin', name: 'groups', title: 'Groups', description: 'Security groups, Microsoft 365 groups and their members.' },
  { profile: 'admin', name: 'roles', title: 'Administrator roles', description: 'Entra ID roles: who holds them and who is eligible.' },
  { profile: 'admin', name: 'tenant', title: 'Tenant', description: 'The organization, its domains and the licences it owns.' },
  { profile: 'admin', name: 'devices', title: 'Directory devices', description: 'Devices registered or joined in Entra ID.' },
  { profile: 'admin', name: 'intune', title: 'Intune', description: 'Managed devices, compliance, configuration and apps.' },
  { profile: 'admin', name: 'apps', title: 'Applications', description: 'App registrations, enterprise applications and the permissions granted to them.' },
  { profile: 'admin', name: 'policies', title: 'Identity policies', description: 'Conditional access, named locations, authentication methods and tenant defaults.' },
  { profile: 'admin', name: 'audit', title: 'Sign-in and audit logs', description: 'Who signed in and who changed what in Entra ID.' },
  { profile: 'admin', name: 'security', title: 'Security', description: 'Defender alerts and incidents, Entra ID Protection risk, Secure Score, advanced hunting.' },
  { profile: 'admin', name: 'service', title: 'Service health', description: 'Microsoft 365 service health, incidents and message centre posts.' },
  { profile: 'admin', name: 'reports', title: 'Reports', description: 'Usage reports and MFA registration.' },
  { profile: 'admin', name: 'graph', title: 'Any Graph read', description: 'A read-only request to any Microsoft Graph address, for what the other tools do not cover.' },
];

export const TOOLS: readonly Tool[] = [
  ...mailTools,
  ...calendarTools,
  ...fileTools,
  ...siteTools,
  ...siteContentTools,
  ...teamsTools,
  ...peopleTools,
  ...userAdminTools,
  ...groupAdminTools,
  ...roleAdminTools,
  ...tenantAdminTools,
  ...deviceAdminTools,
  ...intuneAdminTools,
  ...appAdminTools,
  ...policyAdminTools,
  ...auditAdminTools,
  ...securityAdminTools,
  ...serviceAdminTools,
  ...reportAdminTools,
  ...graphAdminTools,
].map(rate);

// A rating for a tool that does not exist is a typo that would leave the real tool unrated.
for (const name of Object.keys(RISK)) {
  if (!TOOLS.some((tool) => tool.name === name)) throw new Error(`src/catalog/risk.ts rates "${name}", which is not a tool`);
}

const categoryByName = new Map(CATEGORIES.map((category) => [category.name, category]));

export function categoryInfo(name: string): CategoryInfo | undefined {
  return categoryByName.get(name);
}
