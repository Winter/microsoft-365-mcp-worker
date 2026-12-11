/** Entra ID administration as the signed-in administrator: users, groups, roles, the tenant, app registrations. */
import type { Graph } from '../graph.ts';
import { ArgumentError } from '../schema.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { cursor, done, flag, getTool, id, listTool, outcomes, p, quote, text, top } from './helpers.ts';

type Definition = Omit<ToolSpec, 'profile' | 'category'>;
const admin = (category: string, tools: Definition[]): ToolSpec[] => tools.map((tool) => ({ ...tool, profile: 'admin', category }));

const user = id('The user: sign-in address (user principal name) or directory id.');
const group = id('Directory id of the group, from groups_list.');
const guid = (description: string): JsonSchema => ({ type: 'string', format: 'uuid', description });

const USER = ['id', 'displayName', 'userPrincipalName', 'mail', 'accountEnabled', 'userType', 'jobTitle', 'department', 'createdDateTime'];
const USER_DETAIL = [
  ...USER, 'givenName', 'surname', 'companyName', 'officeLocation', 'mobilePhone', 'businessPhones', 'usageLocation', 'employeeId', 'city', 'country',
  'onPremisesSyncEnabled', 'onPremisesLastSyncDateTime', 'lastPasswordChangeDateTime', 'passwordPolicies', 'assignedLicenses', 'proxyAddresses', 'externalUserState',
];
const GROUP = ['id', 'displayName', 'description', 'mail', 'mailEnabled', 'securityEnabled', 'groupTypes', 'membershipRule', 'visibility', 'createdDateTime'];
const MEMBER = 'id,displayName,userPrincipalName,mail,accountEnabled,userType';

/** A temporary password that meets Entra's complexity rules: 20 characters from all four classes. */
function temporaryPassword(): string {
  const classes = ['ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnopqrstuvwxyz', '23456789', '!#$%*+-=?@'];
  const all = classes.join('');
  const random = crypto.getRandomValues(new Uint32Array(40));
  const chars = classes.map((set, index) => set[random[index]! % set.length]!);
  for (let index = chars.length; index < 20; index++) chars.push(all[random[index]! % all.length]!);
  // Shuffle, so the first four are not always one of each class in order.
  for (let index = chars.length - 1; index > 0; index--) {
    const other = random[20 + index]! % (index + 1);
    [chars[index], chars[other]] = [chars[other]!, chars[index]!];
  }
  return chars.join('');
}

/** What kind of directory object a member is, in a word. */
function kind(entry: any): string {
  return String(entry['@odata.type'] ?? '').replace('#microsoft.graph.', '') || 'object';
}

const PROFILE_FIELDS: Record<string, JsonSchema> = {
  displayName: text('Full name.', 256),
  givenName: text('First name.', 64),
  surname: text('Last name.', 64),
  jobTitle: text('Job title.', 128),
  department: text('Department.', 64),
  companyName: text('Company.', 64),
  officeLocation: text('Office.', 128),
  mobilePhone: text('Mobile number.', 64),
  businessPhones: { type: 'array', maxItems: 1, items: { type: 'string', maxLength: 64 }, description: 'Work number (Microsoft 365 keeps one).' },
  usageLocation: { type: 'string', pattern: '^[A-Za-z]{2}$', description: 'Two-letter country code. Needed before a licence can be assigned.' },
  employeeId: text('Employee id.', 16),
  city: text('City.', 128),
  country: text('Country.', 128),
};

// --- users ------------------------------------------------------------------

export const userAdminTools: ToolSpec[] = [
  listTool({
    name: 'users_list',
    category: 'users',
    title: 'List or search users',
    description: 'The users of the tenant: members and guests. Search by name or address, or filter.',
    path: '/users',
    scopes: ['User.Read.All'],
    select: USER,
    searchIn: ['displayName', 'mail', 'userPrincipalName'],
    advanced: true,
    orderby: 'displayName',
    filterHelp: "E.g. accountEnabled eq false, userType eq 'Guest', department eq 'Sales', assignedLicenses/$count eq 0, startswith(displayName,'A').",
    keywords: ['accounts', 'people', 'directory', 'guests', 'members', 'entra', 'azure ad', 'disabled', 'unlicensed'],
  }),
  getTool({
    name: 'users_get',
    category: 'users',
    title: 'Show a user',
    description: 'One user account in detail. Add "signInActivity" to select for their last sign-in (needs AuditLog.Read.All and Entra ID P1).',
    idName: 'user',
    idDescription: 'Sign-in address (user principal name) or directory id.',
    path: (value) => p`/users/${value}`,
    scopes: ['User.Read.All'],
    select: USER_DETAIL,
    keywords: ['account', 'profile', 'entra', 'azure ad', 'last sign-in'],
  }),
  ...admin('users', [
    {
      name: 'users_list_memberships',
      access: 'read',
      title: 'List what a user belongs to',
      description: 'The groups, directory roles and administrative units a user is in, including through nested groups unless directOnly is set.',
      input: { user, directOnly: flag('Only direct memberships.'), top: top(100, 200), cursor },
      required: ['user'],
      scopes: ['User.Read.All', 'GroupMember.Read.All'],
      keywords: ['groups', 'roles', 'member of', 'access', 'entra'],
      async run(graph, a) {
        const page = await graph.list({
          path: `${p`/users/${a.user}`}/${a.directOnly ? 'memberOf' : 'transitiveMemberOf'}`,
          query: { $select: 'id,displayName,description,mail,securityEnabled,groupTypes', $top: a.top ?? 100 },
          cursor: a.cursor,
        });
        return { json: { ...page, value: page.value.map((entry) => ({ ...entry, '@odata.type': undefined, kind: kind(entry) })) } };
      },
    },
    {
      name: 'users_list_licenses',
      access: 'read',
      title: 'List a user\'s licences',
      description: 'The licences assigned to a user, with the service plans in each and whether they are on.',
      input: { user },
      required: ['user'],
      scopes: ['User.Read.All'],
      keywords: ['license', 'licence', 'sku', 'subscription', 'plans', 'e3', 'e5'],
      async run(graph, a) {
        const page = await graph.list({ path: p`/users/${a.user}/licenseDetails` });
        return {
          json: {
            value: page.value.map((entry) => ({
              skuId: entry.skuId,
              sku: entry.skuPartNumber,
              plans: (entry.servicePlans ?? []).map((plan: any) => ({ name: plan.servicePlanName, id: plan.servicePlanId, status: plan.provisioningStatus })),
            })),
          },
        };
      },
    },
    {
      name: 'users_list_auth_methods',
      access: 'read',
      title: 'List a user\'s sign-in methods',
      description: 'The authentication methods a user has registered: password, authenticator app, phone, FIDO2 keys, Windows Hello and so on. Shows whether they can do MFA.',
      input: { user },
      required: ['user'],
      scopes: ['UserAuthenticationMethod.Read.All'],
      keywords: ['mfa', 'multi-factor', '2fa', 'authenticator', 'fido', 'passkey', 'phone', 'authentication'],
      async run(graph, a) {
        const page = await graph.list({ path: p`/users/${a.user}/authentication/methods` });
        return { json: { value: page.value.map((entry) => ({ ...entry, '@odata.type': undefined, kind: kind(entry).replace(/AuthenticationMethod$/, '') })) } };
      },
    },
    {
      name: 'users_list_devices',
      access: 'read',
      title: 'List a user\'s devices',
      description: 'The devices registered to a user in Entra ID.',
      input: { user },
      required: ['user'],
      scopes: ['User.Read.All', 'Device.Read.All'],
      keywords: ['registered devices', 'laptop', 'phone', 'entra'],
      async run(graph, a) {
        return {
          json: await graph.list({
            path: p`/users/${a.user}/registeredDevices`,
            query: { $select: 'id,deviceId,displayName,operatingSystem,operatingSystemVersion,accountEnabled,trustType,isCompliant,isManaged,approximateLastSignInDateTime' },
          }),
        };
      },
    },
  ]),
  listTool({
    name: 'users_list_deleted',
    category: 'users',
    title: 'List deleted users',
    description: 'Users deleted in the last 30 days, which can still be restored with users_restore.',
    path: '/directory/deletedItems/microsoft.graph.user',
    scopes: ['User.Read.All'],
    select: ['id', 'displayName', 'userPrincipalName', 'mail', 'deletedDateTime'],
    keywords: ['recycle bin', 'removed', 'restore', 'recover'],
  }),
  ...admin('users', [
    {
      name: 'users_create',
      access: 'write',
      title: 'Create a user',
      description:
        'Creates a user account with a temporary password, which is returned once: pass it to the person through a safe channel. They must change it at first sign-in. The account has no licence until users_assign_licenses.',
      input: {
        userPrincipalName: { type: 'string', format: 'email', description: 'Sign-in address, on one of the tenant\'s verified domains.' },
        ...PROFILE_FIELDS,
        accountEnabled: flag('Whether the person can sign in (default true).'),
      },
      required: ['userPrincipalName', 'displayName'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['new user', 'onboard', 'add account', 'new hire', 'provision'],
      async run(graph, a) {
        const { userPrincipalName, accountEnabled, ...profile } = a;
        const password = temporaryPassword();
        const created = await graph.json({
          method: 'POST',
          path: '/users',
          body: {
            ...profile,
            userPrincipalName,
            mailNickname: String(userPrincipalName).split('@')[0]!.replace(/[^A-Za-z0-9._-]/g, ''),
            accountEnabled: accountEnabled ?? true,
            passwordProfile: { password, forceChangePasswordNextSignIn: true },
          },
        });
        return done('User created.', { id: created.id, userPrincipalName: created.userPrincipalName, temporaryPassword: password });
      },
    },
    {
      name: 'users_update',
      access: 'write',
      title: 'Update a user\'s profile',
      description: 'Changes profile fields of a user, and optionally their manager. Only the fields given change. Sign-in state, passwords and licences have their own tools.',
      input: { user, ...PROFILE_FIELDS, managerId: guid('Directory id of the new manager.') },
      required: ['user'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['edit user', 'change', 'job title', 'department', 'manager', 'usage location'],
      async run(graph, a) {
        const { user: target, managerId, ...changes } = a;
        if (!Object.keys(changes).length && !managerId) throw new ArgumentError('Give at least one field to change.');
        if (Object.keys(changes).length) await graph.json({ method: 'PATCH', path: p`/users/${target}`, body: changes });
        if (managerId) {
          await graph.json({ method: 'PUT', path: `${p`/users/${target}`}/manager/$ref`, body: { '@odata.id': graph.reference(p`/users/${managerId}`) } });
        }
        return done('User updated.');
      },
    },
    {
      name: 'users_assign_licenses',
      access: 'write',
      title: 'Assign or remove licences',
      description: 'Adds and removes licences on a user in one step. Licence ids (skuId) come from tenant_list_licenses. The user needs a usageLocation first.',
      input: {
        user,
        add: {
          type: 'array',
          maxItems: 20,
          description: 'Licences to add.',
          items: {
            type: 'object',
            properties: {
              skuId: guid('Id of the licence.'),
              disabledPlans: { type: 'array', maxItems: 100, items: { type: 'string', format: 'uuid' }, description: 'Service plan ids to leave switched off.' },
            },
            required: ['skuId'],
            additionalProperties: false,
          },
        },
        remove: { type: 'array', maxItems: 20, items: { type: 'string', format: 'uuid' }, description: 'Ids of licences to remove.' },
      },
      required: ['user'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['license', 'licence', 'sku', 'subscription', 'e3', 'e5', 'unassign'],
      async run(graph, a) {
        if (!a.add?.length && !a.remove?.length) throw new ArgumentError('Give "add", "remove" or both.');
        await graph.json({
          method: 'POST',
          path: p`/users/${a.user}/assignLicense`,
          body: { addLicenses: (a.add ?? []).map((entry: any) => ({ skuId: entry.skuId, disabledPlans: entry.disabledPlans ?? [] })), removeLicenses: a.remove ?? [] },
        });
        return done('Licences updated.');
      },
    },
    {
      name: 'users_restore',
      access: 'write',
      title: 'Restore a deleted user',
      description: 'Brings back a user deleted in the last 30 days, with their mailbox, files and memberships.',
      input: { id: guid('Directory id of the deleted user, from users_list_deleted.') },
      required: ['id'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['undelete', 'recover', 'recycle bin'],
      async run(graph, a) {
        const restored = await graph.json({ method: 'POST', path: p`/directory/deletedItems/${a.id}/restore` });
        return done('User restored.', { id: restored?.id, userPrincipalName: restored?.userPrincipalName });
      },
    },
    {
      name: 'users_delete',
      access: 'delete',
      title: 'Delete a user',
      description: 'Deletes a user account. It can be restored for 30 days with users_restore; after that the account, mailbox and OneDrive are gone for good.',
      input: { user },
      required: ['user'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['remove user', 'offboard', 'terminate', 'leaver'],
      async run(graph, a) {
        if ([graph.session.user.id.toLowerCase(), graph.session.user.upn.toLowerCase()].includes(String(a.user).toLowerCase())) throw new ArgumentError('This is the account you are signed in with. It is not deleted from here.');
        await graph.json({ method: 'DELETE', path: p`/users/${a.user}` });
        return done('User deleted. It can be restored for 30 days.');
      },
    },
    {
      name: 'users_revoke_sessions',
      access: 'execute',
      title: 'Sign a user out everywhere',
      description: 'Revokes all of a user\'s refresh tokens and sessions, so every device and app has to sign in again. Access tokens already issued last up to an hour.',
      input: { user },
      required: ['user'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['sign out', 'log out', 'revoke tokens', 'compromised', 'incident response', 'kick'],
      async run(graph, a) {
        await graph.json({ method: 'POST', path: p`/users/${a.user}/revokeSignInSessions` });
        return done('Sessions revoked.');
      },
    },
    {
      name: 'users_set_account_enabled',
      access: 'execute',
      title: 'Block or unblock sign-in',
      description: 'Blocks a user from signing in, or lets them sign in again. Blocking does not end sessions already open: follow it with users_revoke_sessions.',
      input: { user, enabled: flag('false blocks sign-in, true allows it.') },
      required: ['user', 'enabled'],
      scopes: ['User.ReadWrite.All'],
      keywords: ['disable account', 'enable account', 'block', 'suspend', 'lock out', 'offboard'],
      async run(graph, a) {
        if (!a.enabled && [graph.session.user.id.toLowerCase(), graph.session.user.upn.toLowerCase()].includes(String(a.user).toLowerCase())) {
          throw new ArgumentError('This is the account you are signed in with. It is not blocked from here.');
        }
        await graph.json({ method: 'PATCH', path: p`/users/${a.user}`, body: { accountEnabled: a.enabled } });
        return done(a.enabled ? 'Sign-in allowed.' : 'Sign-in blocked.');
      },
    },
    {
      name: 'users_reset_password',
      access: 'execute',
      title: 'Reset a user\'s password',
      description:
        'Sets a new temporary password on a user, returned once: pass it to the person through a safe channel. They must change it at next sign-in. Does not work for accounts synced from on-premises without password writeback.',
      input: { user },
      required: ['user'],
      scopes: ['User-PasswordProfile.ReadWrite.All'],
      keywords: ['password', 'forgot', 'locked out', 'temporary password', 'credentials'],
      async run(graph, a) {
        const password = temporaryPassword();
        await graph.json({ method: 'PATCH', path: p`/users/${a.user}`, body: { passwordProfile: { password, forceChangePasswordNextSignIn: true } } });
        return done('Password reset.', { temporaryPassword: password });
      },
    },
  ]),
];

// --- groups -----------------------------------------------------------------

async function memberList(graph: Graph, path: string, a: any): Promise<unknown> {
  const page = await graph.list({ path, query: { $select: MEMBER, $top: a.top ?? 100 }, cursor: a.cursor });
  return { ...page, value: page.value.map((entry) => ({ ...entry, '@odata.type': undefined, kind: kind(entry) })) };
}

const members: JsonSchema = { type: 'array', minItems: 1, maxItems: 20, items: { type: 'string', format: 'uuid' }, description: 'Directory ids of the users, groups or devices.' };
const role: JsonSchema = { type: 'string', enum: ['member', 'owner'], description: 'member (default) or owner.' };

export const groupAdminTools: ToolSpec[] = [
  listTool({
    name: 'groups_list',
    category: 'groups',
    title: 'List or search groups',
    description: 'Security groups, Microsoft 365 groups (and the teams built on them) and distribution lists.',
    path: '/groups',
    scopes: ['Group.Read.All'],
    select: GROUP,
    searchIn: ['displayName', 'mail', 'description'],
    advanced: true,
    orderby: 'displayName',
    filterHelp: "E.g. securityEnabled eq true, groupTypes/any(t:t eq 'Unified') for Microsoft 365 groups, groupTypes/any(t:t eq 'DynamicMembership').",
    keywords: ['security group', 'distribution list', 'microsoft 365 group', 'team', 'entra'],
  }),
  getTool({
    name: 'groups_get',
    category: 'groups',
    title: 'Show a group',
    description: 'One group in detail.',
    idName: 'group',
    idDescription: 'Directory id of the group.',
    path: (value) => p`/groups/${value}`,
    scopes: ['Group.Read.All'],
    select: [...GROUP, 'onPremisesSyncEnabled', 'isAssignableToRole', 'membershipRuleProcessingState', 'proxyAddresses', 'renewedDateTime'],
  }),
  ...admin('groups', [
    {
      name: 'groups_list_members',
      access: 'read',
      title: 'List the members of a group',
      description: 'Who is in a group. Set nested to include the members of groups inside it.',
      input: { group, nested: flag('Include members of nested groups.'), top: top(100, 200), cursor },
      required: ['group'],
      scopes: ['GroupMember.Read.All'],
      keywords: ['membership', 'who is in'],
      async run(graph, a) {
        return { json: await memberList(graph, `${p`/groups/${a.group}`}/${a.nested ? 'transitiveMembers' : 'members'}`, a) };
      },
    },
    {
      name: 'groups_list_owners',
      access: 'read',
      title: 'List the owners of a group',
      description: 'The owners of a group: the people who can manage its membership and settings.',
      input: { group, top: top(100, 200), cursor },
      required: ['group'],
      scopes: ['GroupMember.Read.All'],
      async run(graph, a) {
        return { json: await memberList(graph, p`/groups/${a.group}/owners`, a) };
      },
    },
    {
      name: 'groups_create',
      access: 'write',
      title: 'Create a group',
      description: 'Creates a security group or a Microsoft 365 group. You become its owner unless owners are given.',
      input: {
        displayName: text('Name of the group.', 256),
        kind: { type: 'string', enum: ['security', 'microsoft365'], description: 'security: for access control. microsoft365: with a shared mailbox, calendar and files.' },
        description: text('What the group is for.', 1024),
        mailNickname: { type: 'string', pattern: '^[A-Za-z0-9._-]{1,64}$', description: 'Mail alias. Worked out from the name when omitted.' },
        owners: { type: 'array', maxItems: 20, items: { type: 'string', format: 'uuid' }, description: 'Directory ids of the owners.' },
        members: { type: 'array', maxItems: 20, items: { type: 'string', format: 'uuid' }, description: 'Directory ids of the first members.' },
      },
      required: ['displayName', 'kind'],
      scopes: ['Group.ReadWrite.All'],
      keywords: ['new group', 'security group', 'microsoft 365 group', 'distribution'],
      async run(graph, a) {
        const unified = a.kind === 'microsoft365';
        const bind = (ids: string[] | undefined) => ids?.map((entry) => graph.reference(p`/directoryObjects/${entry}`));
        const created = await graph.json({
          method: 'POST',
          path: '/groups',
          body: {
            displayName: a.displayName,
            ...(a.description ? { description: a.description } : {}),
            mailNickname: a.mailNickname ?? (String(a.displayName).replace(/[^A-Za-z0-9]/g, '').slice(0, 48) || 'group'),
            mailEnabled: unified,
            securityEnabled: !unified,
            groupTypes: unified ? ['Unified'] : [],
            ...(a.owners?.length ? { 'owners@odata.bind': bind(a.owners) } : {}),
            ...(a.members?.length ? { 'members@odata.bind': bind(a.members) } : {}),
          },
        });
        return done('Group created.', { id: created.id, displayName: created.displayName, ...(created.mail ? { mail: created.mail } : {}) });
      },
    },
    {
      name: 'groups_update',
      access: 'write',
      title: 'Update a group',
      description: 'Changes the name, description or visibility of a group.',
      input: {
        group,
        displayName: text('New name.', 256),
        description: text('New description.', 1024),
        visibility: { type: 'string', enum: ['Private', 'Public'], description: 'Microsoft 365 groups only.' },
      },
      required: ['group'],
      scopes: ['Group.ReadWrite.All'],
      keywords: ['rename group', 'edit group'],
      async run(graph, a) {
        const { group: target, ...changes } = a;
        if (!Object.keys(changes).length) throw new ArgumentError('Give at least one field to change.');
        await graph.json({ method: 'PATCH', path: p`/groups/${target}`, body: changes });
        return done('Group updated.');
      },
    },
    {
      name: 'groups_add_members',
      access: 'write',
      title: 'Add members or owners to a group',
      description: 'Adds users, groups or devices to a group, as members or as owners. Whatever the group gives access to, they get. Reports the outcome for each.',
      input: { group, members, role },
      required: ['group', 'members'],
      scopes: ['GroupMember.ReadWrite.All'],
      keywords: ['add to group', 'membership', 'grant access', 'join'],
      async run(graph, a) {
        const collection = a.role === 'owner' ? 'owners' : 'members';
        return outcomes(graph, a.members as string[], async (member) => {
          await graph.json({ method: 'POST', path: `${p`/groups/${a.group}`}/${collection}/$ref`, body: { '@odata.id': graph.reference(p`/directoryObjects/${member}`) } });
        });
      },
    },
    {
      name: 'groups_remove_members',
      access: 'write',
      title: 'Remove members or owners from a group',
      description: 'Takes users, groups or devices out of a group. They lose whatever the group gave access to. Reports the outcome for each.',
      input: { group, members, role },
      required: ['group', 'members'],
      scopes: ['GroupMember.ReadWrite.All'],
      keywords: ['remove from group', 'membership', 'revoke access', 'leave'],
      async run(graph, a) {
        const collection = a.role === 'owner' ? 'owners' : 'members';
        return outcomes(graph, a.members as string[], async (member) => {
          await graph.json({ method: 'DELETE', path: `${p`/groups/${a.group}`}/${collection}${p`/${member}`}/$ref` });
        });
      },
    },
    {
      name: 'groups_delete',
      access: 'delete',
      title: 'Delete a group',
      description: 'Deletes a group. A Microsoft 365 group (with its team, mailbox and site) can be restored for 30 days in the admin centre; a security group is gone at once.',
      input: { group },
      required: ['group'],
      scopes: ['Group.ReadWrite.All'],
      keywords: ['remove group'],
      async run(graph, a) {
        await graph.json({ method: 'DELETE', path: p`/groups/${a.group}` });
        return done('Group deleted.');
      },
    },
  ]),
];

// --- roles ------------------------------------------------------------------

async function roleNames(graph: Graph): Promise<Map<string, string>> {
  const page = await graph.list({ path: '/roleManagement/directory/roleDefinitions', query: { $select: 'id,displayName' } });
  return new Map(page.value.map((entry) => [entry.id, entry.displayName]));
}

function assignmentFilter(a: any): string | undefined {
  const parts = [a.roleDefinitionId ? `roleDefinitionId eq ${quote(a.roleDefinitionId)}` : undefined, a.principalId ? `principalId eq ${quote(a.principalId)}` : undefined].filter(Boolean);
  return parts.length ? parts.join(' and ') : undefined;
}

async function assignments(graph: Graph, path: string, a: any, extra: (entry: any) => Record<string, unknown> = () => ({})): Promise<unknown> {
  const [page, names] = await Promise.all([graph.list({ path, query: { $filter: assignmentFilter(a), $expand: 'principal' }, cursor: a.cursor }), roleNames(graph)]);
  return {
    ...page,
    value: page.value.map((entry) => ({
      id: entry.id,
      role: names.get(entry.roleDefinitionId) ?? entry.roleDefinitionId,
      roleDefinitionId: entry.roleDefinitionId,
      principalId: entry.principalId,
      principal: entry.principal?.displayName,
      ...(entry.principal?.userPrincipalName ? { userPrincipalName: entry.principal.userPrincipalName } : {}),
      principalKind: kind(entry.principal ?? {}),
      scope: entry.directoryScopeId,
      ...extra(entry),
    })),
  };
}

const roleFilters = {
  roleDefinitionId: guid('Only assignments of this role, from roles_list_definitions.'),
  principalId: guid('Only assignments to this user, group or service principal.'),
  cursor,
};

export const roleAdminTools: ToolSpec[] = [
  listTool({
    name: 'roles_list_definitions',
    category: 'roles',
    title: 'List directory roles',
    description: 'The Entra ID administrator roles that exist, built-in and custom, with their ids.',
    path: '/roleManagement/directory/roleDefinitions',
    scopes: ['RoleManagement.Read.Directory'],
    select: ['id', 'displayName', 'description', 'isBuiltIn', 'isEnabled'],
    noTop: true,
    filterHelp: "E.g. displayName eq 'Global Administrator', isBuiltIn eq false.",
    keywords: ['admin roles', 'global administrator', 'rbac', 'entra', 'privileged'],
  }),
  ...admin('roles', [
    {
      name: 'roles_list_assignments',
      access: 'read',
      title: 'List who holds which role',
      description: 'Active role assignments: who has which administrator role, over what scope. Without a filter, every assignment in the tenant.',
      input: roleFilters,
      scopes: ['RoleManagement.Read.Directory'],
      keywords: ['admins', 'administrators', 'global administrator', 'privileged', 'who is admin', 'rbac'],
      async run(graph, a) {
        return { json: await assignments(graph, '/roleManagement/directory/roleAssignments', a) };
      },
    },
    {
      name: 'roles_list_eligible',
      access: 'read',
      title: 'List who is eligible for which role',
      description: 'Privileged Identity Management eligibility: who can activate which administrator role. Needs Entra ID P2.',
      input: roleFilters,
      scopes: ['RoleManagement.Read.Directory'],
      keywords: ['pim', 'privileged identity management', 'eligible', 'just in time', 'activation'],
      async run(graph, a) {
        return {
          json: await assignments(graph, '/roleManagement/directory/roleEligibilitySchedules', a, (entry) => ({
            status: entry.status,
            start: entry.scheduleInfo?.startDateTime,
            end: entry.scheduleInfo?.expiration?.endDateTime ?? 'no end',
          })),
        };
      },
    },
    {
      name: 'roles_assign',
      access: 'execute',
      title: 'Assign a directory role',
      description: 'Gives a user, group or service principal an administrator role, permanently and active at once. This grants standing administrative power: confirm the role and the person first.',
      input: {
        principalId: guid('Directory id of who gets the role.'),
        roleDefinitionId: guid('Id of the role, from roles_list_definitions.'),
        scope: { type: 'string', pattern: '^/(administrativeUnits/[0-9a-fA-F-]{36})?$', description: 'Where the role applies: "/" for the whole tenant (default) or "/administrativeUnits/{id}".' },
      },
      required: ['principalId', 'roleDefinitionId'],
      scopes: ['RoleManagement.ReadWrite.Directory'],
      keywords: ['make admin', 'grant role', 'promote', 'global administrator', 'rbac'],
      async run(graph, a) {
        const created = await graph.json({
          method: 'POST',
          path: '/roleManagement/directory/roleAssignments',
          body: { principalId: a.principalId, roleDefinitionId: a.roleDefinitionId, directoryScopeId: a.scope ?? '/' },
        });
        return done('Role assigned.', { id: created.id });
      },
    },
    {
      name: 'roles_remove_assignment',
      access: 'execute',
      title: 'Remove a role assignment',
      description: 'Takes an administrator role away from whoever holds it through this assignment.',
      input: { assignmentId: id('Id of the assignment, from roles_list_assignments.') },
      required: ['assignmentId'],
      scopes: ['RoleManagement.ReadWrite.Directory'],
      keywords: ['revoke role', 'demote', 'remove admin', 'rbac'],
      async run(graph, a) {
        await graph.json({ method: 'DELETE', path: p`/roleManagement/directory/roleAssignments/${a.assignmentId}` });
        return done('Role assignment removed.');
      },
    },
  ]),
];

// --- tenant -----------------------------------------------------------------

export const tenantAdminTools: ToolSpec[] = admin('tenant', [
  {
    name: 'tenant_get_organization',
    access: 'read',
    title: 'Show the tenant',
    description: 'The organization itself: name, tenant id, verified domains, country, directory sync state and technical contacts.',
    input: {},
    scopes: ['Organization.Read.All'],
    keywords: ['organization', 'company', 'tenant id', 'directory sync', 'entra connect'],
    async run(graph) {
      const page = await graph.list({
        path: '/organization',
        query: { $select: 'id,displayName,tenantType,countryLetterCode,preferredLanguage,createdDateTime,onPremisesSyncEnabled,onPremisesLastSyncDateTime,technicalNotificationMails,securityComplianceNotificationMails,verifiedDomains' },
      });
      return { json: page.value[0] ?? {} };
    },
  },
  {
    name: 'tenant_list_domains',
    access: 'read',
    title: 'List domains',
    description: 'The domains added to the tenant, whether each is verified, default or federated, and what it is used for.',
    input: {},
    scopes: ['Domain.Read.All'],
    keywords: ['dns', 'custom domain', 'verified', 'federated'],
    async run(graph) {
      return { json: await graph.list({ path: '/domains', query: { $select: 'id,isDefault,isInitial,isVerified,authenticationType,supportedServices,passwordValidityPeriodInDays' } }) };
    },
  },
  {
    name: 'tenant_list_licenses',
    access: 'read',
    title: 'List licences the tenant owns',
    description: 'Every licence (SKU) the organization has bought: how many are owned, assigned and free, with the skuId users_assign_licenses takes.',
    input: { includePlans: flag('Also list the service plans inside each licence.') },
    scopes: ['Organization.Read.All'],
    keywords: ['license', 'licence', 'sku', 'subscription', 'seats', 'available', 'e3', 'e5'],
    async run(graph, a) {
      const page = await graph.list({ path: '/subscribedSkus' });
      return {
        json: {
          value: page.value.map((entry) => ({
            skuId: entry.skuId,
            sku: entry.skuPartNumber,
            status: entry.capabilityStatus,
            owned: entry.prepaidUnits?.enabled,
            assigned: entry.consumedUnits,
            free: typeof entry.prepaidUnits?.enabled === 'number' ? entry.prepaidUnits.enabled - (entry.consumedUnits ?? 0) : undefined,
            ...(entry.prepaidUnits?.suspended ? { suspended: entry.prepaidUnits.suspended } : {}),
            ...(entry.prepaidUnits?.warning ? { inGracePeriod: entry.prepaidUnits.warning } : {}),
            ...(a.includePlans ? { plans: (entry.servicePlans ?? []).map((plan: any) => ({ id: plan.servicePlanId, name: plan.servicePlanName })) } : {}),
          })),
        },
      };
    },
  },
]);

// --- apps -------------------------------------------------------------------

const principal = id('Directory (object) id of the service principal, from apps_list_service_principals.');

export const appAdminTools: ToolSpec[] = [
  listTool({
    name: 'apps_list_applications',
    category: 'apps',
    title: 'List app registrations',
    description: 'The applications registered in this tenant, with when their secrets and certificates expire (never the secrets themselves).',
    path: '/applications',
    scopes: ['Application.Read.All'],
    select: ['id', 'appId', 'displayName', 'signInAudience', 'createdDateTime', 'passwordCredentials', 'keyCredentials'],
    searchIn: ['displayName'],
    advanced: true,
    filterHelp: "E.g. appId eq '{client id}', signInAudience eq 'AzureADMultipleOrgs'.",
    keywords: ['app registration', 'client id', 'secret expiry', 'certificate', 'entra'],
  }),
  getTool({
    name: 'apps_get_application',
    category: 'apps',
    title: 'Show an app registration',
    description: 'One app registration: its redirect addresses, the API permissions it asks for, and when its credentials expire.',
    idName: 'application',
    idDescription: 'Directory (object) id of the application, from apps_list_applications. Not the client id.',
    path: (value) => p`/applications/${value}`,
    scopes: ['Application.Read.All'],
    select: ['id', 'appId', 'displayName', 'description', 'signInAudience', 'createdDateTime', 'web', 'spa', 'publicClient', 'requiredResourceAccess', 'passwordCredentials', 'keyCredentials', 'identifierUris', 'appRoles'],
  }),
  listTool({
    name: 'apps_list_service_principals',
    category: 'apps',
    title: 'List enterprise applications',
    description: 'Service principals: the apps (yours, Microsoft\'s and third parties\') that can sign in to or act in this tenant.',
    path: '/servicePrincipals',
    scopes: ['Application.Read.All'],
    select: ['id', 'appId', 'displayName', 'servicePrincipalType', 'accountEnabled', 'appOwnerOrganizationId', 'appRoleAssignmentRequired', 'tags'],
    searchIn: ['displayName'],
    advanced: true,
    filterHelp: "E.g. appId eq '{client id}', servicePrincipalType eq 'Application', tags/any(t:t eq 'WindowsAzureActiveDirectoryIntegratedApp').",
    keywords: ['enterprise app', 'service principal', 'third party', 'integration', 'managed identity'],
  }),
  getTool({
    name: 'apps_get_service_principal',
    category: 'apps',
    title: 'Show an enterprise application',
    description: 'One service principal in detail.',
    idName: 'servicePrincipal',
    idDescription: 'Directory (object) id of the service principal.',
    path: (value) => p`/servicePrincipals/${value}`,
    scopes: ['Application.Read.All'],
    select: ['id', 'appId', 'displayName', 'description', 'servicePrincipalType', 'accountEnabled', 'appOwnerOrganizationId', 'appRoleAssignmentRequired', 'homepage', 'replyUrls', 'servicePrincipalNames', 'tags', 'passwordCredentials', 'keyCredentials', 'appRoles', 'oauth2PermissionScopes'],
  }),
  ...admin('apps', [
    {
      name: 'apps_list_permission_grants',
      access: 'read',
      title: 'List delegated permission grants',
      description: 'Which delegated permissions (OAuth scopes) have been consented to, for an app or across the tenant: by an administrator for everyone, or by single users. Useful for spotting over-permissioned apps.',
      input: {
        servicePrincipalId: guid('Only grants to this app (the object id of its service principal).'),
        userId: guid('Only grants consented by this user.'),
        top: top(100, 200),
        cursor,
      },
      scopes: ['Directory.Read.All'],
      keywords: ['consent', 'oauth', 'scopes', 'delegated permissions', 'illicit consent', 'admin consent'],
      async run(graph, a) {
        const filter = [a.servicePrincipalId ? `clientId eq ${quote(a.servicePrincipalId)}` : undefined, a.userId ? `principalId eq ${quote(a.userId)}` : undefined].filter(Boolean).join(' and ');
        return { json: await graph.list({ path: '/oauth2PermissionGrants', query: { $filter: filter || undefined, $top: a.top ?? 100 }, cursor: a.cursor }) };
      },
    },
    {
      name: 'apps_list_app_role_assignments',
      access: 'read',
      title: 'List application permissions and assignments',
      description: 'For a service principal: the application permissions (app roles) it has been granted on other APIs, or with assignedTo, the users, groups and apps assigned to it.',
      input: { servicePrincipal: principal, assignedTo: flag('List who is assigned to this app, instead of what this app has been granted.'), top: top(100, 200), cursor },
      required: ['servicePrincipal'],
      scopes: ['Application.Read.All'],
      keywords: ['application permissions', 'app roles', 'who has access', 'assigned users'],
      async run(graph, a) {
        return {
          json: await graph.list({ path: `${p`/servicePrincipals/${a.servicePrincipal}`}/${a.assignedTo ? 'appRoleAssignedTo' : 'appRoleAssignments'}`, query: { $top: a.top ?? 100 }, cursor: a.cursor }),
        };
      },
    },
  ]),
];
