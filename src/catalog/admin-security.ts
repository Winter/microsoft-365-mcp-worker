/** Policies, logs, security, service health and reports as the signed-in administrator, plus a generic Graph read. */
import { renderFile } from '../extract.ts';
import { clean } from '../graph.ts';
import { ArgumentError } from '../schema.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { cursor, dateTime, done, flag, getTool, id, listTool, p, quote, text, top, utc } from './helpers.ts';

type Definition = Omit<ToolSpec, 'profile' | 'category'>;
const admin = (category: string, tools: Definition[]): ToolSpec[] => tools.map((tool) => ({ ...tool, profile: 'admin', category }));

// --- policies ---------------------------------------------------------------

const single = (name: string, title: string, description: string, path: string, keywords: string[]): Definition => ({
  name,
  access: 'read',
  title,
  description,
  input: {},
  scopes: ['Policy.Read.All'],
  keywords,
  async run(graph) {
    return { json: await graph.json({ path }) };
  },
});

export const policyAdminTools: ToolSpec[] = [
  listTool({
    name: 'policies_list_conditional_access',
    category: 'policies',
    title: 'List conditional access policies',
    description: 'The conditional access policies with their state, conditions and controls.',
    path: '/identity/conditionalAccess/policies',
    scopes: ['Policy.Read.All'],
    filterHelp: "E.g. state eq 'enabled', state eq 'enabledForReportingButNotEnforced'.",
    keywords: ['ca policy', 'mfa requirement', 'sign-in rules', 'zero trust', 'entra'],
  }),
  getTool({
    name: 'policies_get_conditional_access',
    category: 'policies',
    title: 'Show a conditional access policy',
    description: 'One conditional access policy in full.',
    idName: 'policy',
    idDescription: 'Id of the policy.',
    path: (value) => p`/identity/conditionalAccess/policies/${value}`,
    scopes: ['Policy.Read.All'],
  }),
  listTool({
    name: 'policies_list_named_locations',
    category: 'policies',
    title: 'List named locations',
    description: 'The IP ranges and countries defined as named locations for conditional access, and which are trusted.',
    path: '/identity/conditionalAccess/namedLocations',
    scopes: ['Policy.Read.All'],
    keywords: ['trusted ip', 'countries', 'office network', 'conditional access'],
  }),
  ...admin('policies', [
    single(
      'policies_get_authorization_policy',
      'Show the authorization policy',
      'Tenant-wide defaults: what ordinary users and guests may do (register apps, create groups and tenants, invite guests, consent to apps, read other users).',
      '/policies/authorizationPolicy',
      ['user settings', 'guest access', 'default permissions', 'user consent', 'invite'],
    ),
    single(
      'policies_get_auth_methods_policy',
      'Show the authentication methods policy',
      'Which sign-in methods the tenant allows and for whom: authenticator app, FIDO2, SMS, voice, temporary access pass, email code, certificates.',
      '/policies/authenticationMethodsPolicy',
      ['mfa methods', 'passwordless', 'fido2', 'sms', 'authenticator', 'registration campaign'],
    ),
    single(
      'policies_get_security_defaults',
      'Show whether security defaults are on',
      'Whether Microsoft\'s security defaults (baseline MFA for everyone) are enabled. They are off in tenants that use conditional access instead.',
      '/policies/identitySecurityDefaultsEnforcementPolicy',
      ['baseline', 'mfa', 'security defaults'],
    ),
  ]),
];

// --- audit ------------------------------------------------------------------

const range = { after: dateTime('Only entries at or after this.'), before: dateTime('Only entries at or before this.') };
const rawFilter = text('An extra OData $filter expression, combined with the other arguments.', 2000);

function conditions(parts: (string | undefined | false)[]): string | undefined {
  const kept = parts.filter(Boolean) as string[];
  return kept.length ? kept.map((part) => `(${part})`).join(' and ') : undefined;
}

export const auditAdminTools: ToolSpec[] = admin('audit', [
  {
    name: 'audit_list_sign_ins',
    access: 'read',
    title: 'Search the sign-in log',
    description:
      'Interactive sign-ins to Entra ID, newest first: who, which app, from where, on what device, whether it succeeded and which conditional access policies applied. Entra keeps 7 to 30 days depending on licence. Needs Entra ID P1.',
    input: {
      user: text('Only this user: sign-in address or directory id.', 320),
      app: text('Only this app: display name or client id.', 256),
      outcome: { type: 'string', enum: ['success', 'failure'], description: 'Only successful or only failed sign-ins.' },
      ipAddress: text('Only sign-ins from this IP address.', 64),
      ...range,
      filter: rawFilter,
      top: top(25, 100),
      cursor,
    },
    scopes: ['AuditLog.Read.All'],
    keywords: ['login history', 'logon', 'failed logins', 'sign-in logs', 'location', 'ip address', 'risky sign-in', 'who logged in', 'entra'],
    async run(graph, a) {
      const isId = (value: string) => /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value);
      const page = await graph.list({
        path: '/auditLogs/signIns',
        query: {
          $filter: conditions([
            a.user && (isId(a.user) ? `userId eq ${quote(a.user)}` : `userPrincipalName eq ${quote(String(a.user).toLowerCase())}`),
            a.app && (isId(a.app) ? `appId eq ${quote(a.app)}` : `appDisplayName eq ${quote(a.app)}`),
            a.outcome === 'success' && 'status/errorCode eq 0',
            a.outcome === 'failure' && 'status/errorCode ne 0',
            a.ipAddress && `ipAddress eq ${quote(a.ipAddress)}`,
            a.after && `createdDateTime ge ${utc(a.after)}`,
            a.before && `createdDateTime le ${utc(a.before)}`,
            a.filter,
          ]),
          $top: a.top ?? 25,
          $orderby: 'createdDateTime desc',
        },
        cursor: a.cursor,
      });
      return {
        json: {
          ...page,
          value: page.value.map((entry) => ({
            id: entry.id,
            time: entry.createdDateTime,
            user: entry.userPrincipalName,
            userId: entry.userId,
            app: entry.appDisplayName,
            resource: entry.resourceDisplayName,
            client: entry.clientAppUsed,
            ip: entry.ipAddress,
            location: [entry.location?.city, entry.location?.state, entry.location?.countryOrRegion].filter(Boolean).join(', ') || undefined,
            outcome: entry.status?.errorCode === 0 ? 'success' : 'failure',
            ...(entry.status?.errorCode ? { errorCode: entry.status.errorCode, reason: entry.status.failureReason } : {}),
            conditionalAccess: entry.conditionalAccessStatus,
            ...(entry.appliedConditionalAccessPolicies?.length
              ? { policies: entry.appliedConditionalAccessPolicies.filter((policy: any) => policy.result !== 'notApplied' && policy.result !== 'notEnabled').map((policy: any) => `${policy.displayName}: ${policy.result}`) }
              : {}),
            ...(entry.riskLevelDuringSignIn && !['none', 'hidden'].includes(entry.riskLevelDuringSignIn) ? { risk: entry.riskLevelDuringSignIn, riskState: entry.riskState } : {}),
            device: [entry.deviceDetail?.displayName, entry.deviceDetail?.operatingSystem, entry.deviceDetail?.browser].filter(Boolean).join(' / ') || undefined,
            ...(entry.deviceDetail?.isCompliant !== undefined ? { deviceCompliant: entry.deviceDetail.isCompliant } : {}),
          })),
        },
      };
    },
  },
  {
    name: 'audit_list_directory_audits',
    access: 'read',
    title: 'Search the directory audit log',
    description:
      'Changes made in Entra ID, newest first: who did what to which user, group, app, role or policy. Entra keeps 7 to 30 days depending on licence.',
    input: {
      category: text('Only this category, e.g. UserManagement, GroupManagement, ApplicationManagement, RoleManagement, Policy, Device.', 64),
      activity: text('Only this activity, exactly as logged, e.g. "Add member to group", "Reset user password", "Add member to role".', 256),
      initiatedBy: text('Only changes made by this user (sign-in address).', 320),
      targetId: text('Only changes to the object with this directory id.', 64),
      ...range,
      filter: rawFilter,
      top: top(25, 100),
      cursor,
    },
    scopes: ['AuditLog.Read.All'],
    keywords: ['audit trail', 'who changed', 'activity log', 'history', 'changes', 'entra'],
    async run(graph, a) {
      const page = await graph.list({
        path: '/auditLogs/directoryAudits',
        query: {
          $filter: conditions([
            a.category && `category eq ${quote(a.category)}`,
            a.activity && `activityDisplayName eq ${quote(a.activity)}`,
            a.initiatedBy && `initiatedBy/user/userPrincipalName eq ${quote(String(a.initiatedBy).toLowerCase())}`,
            a.targetId && `targetResources/any(t:t/id eq ${quote(a.targetId)})`,
            a.after && `activityDateTime ge ${utc(a.after)}`,
            a.before && `activityDateTime le ${utc(a.before)}`,
            a.filter,
          ]),
          $top: a.top ?? 25,
          $orderby: 'activityDateTime desc',
        },
        cursor: a.cursor,
      });
      return {
        json: {
          ...page,
          value: page.value.map((entry) => ({
            id: entry.id,
            time: entry.activityDateTime,
            activity: entry.activityDisplayName,
            category: entry.category,
            result: entry.result,
            ...(entry.resultReason ? { reason: entry.resultReason } : {}),
            by: entry.initiatedBy?.user?.userPrincipalName ?? entry.initiatedBy?.app?.displayName ?? entry.initiatedBy?.user?.id,
            targets: (entry.targetResources ?? []).map((target: any) => ({
              type: target.type,
              id: target.id,
              name: target.displayName ?? target.userPrincipalName,
              ...(target.modifiedProperties?.length
                ? { changes: target.modifiedProperties.slice(0, 15).map((change: any) => ({ property: change.displayName, from: String(change.oldValue ?? '').slice(0, 300), to: String(change.newValue ?? '').slice(0, 300) })) }
                : {}),
            })),
          })),
        },
      };
    },
  },
]);

// --- security ---------------------------------------------------------------

const classification: JsonSchema = { type: 'string', enum: ['unknown', 'falsePositive', 'truePositive', 'informationalExpectedActivity'] };
const determination: JsonSchema = {
  type: 'string',
  enum: ['unknown', 'apt', 'malware', 'securityPersonnel', 'securityTesting', 'unwantedSoftware', 'other', 'multiStagedAttack', 'compromisedAccount', 'phishing', 'maliciousUserActivity', 'notMalicious', 'notEnoughDataToValidate', 'confirmedActivity', 'lineOfBusinessApplication'],
};
const userIds: JsonSchema = { type: 'array', minItems: 1, maxItems: 60, items: { type: 'string', format: 'uuid' }, description: 'Directory ids of the users.' };

export const securityAdminTools: ToolSpec[] = [
  listTool({
    name: 'security_list_alerts',
    category: 'security',
    title: 'List security alerts',
    description: 'Alerts from Microsoft Defender XDR, Entra ID Protection, Purview and the other Microsoft security products, newest first.',
    path: '/security/alerts_v2',
    scopes: ['SecurityAlert.Read.All'],
    select: ['id', 'title', 'severity', 'status', 'classification', 'determination', 'category', 'serviceSource', 'detectionSource', 'createdDateTime', 'lastUpdateDateTime', 'incidentId', 'assignedTo'],
    orderby: 'createdDateTime desc',
    defaultTop: 20,
    maxTop: 50,
    filterHelp: "E.g. status eq 'new', severity eq 'high', serviceSource eq 'microsoftDefenderForEndpoint', createdDateTime ge 2026-01-01T00:00:00Z.",
    keywords: ['defender', 'threats', 'detections', 'soc', 'xdr', 'incident response'],
  }),
  getTool({
    name: 'security_get_alert',
    category: 'security',
    title: 'Show a security alert',
    description: 'One alert in full, with its description, recommended actions and evidence (users, devices, files, IP addresses, processes).',
    idName: 'alert',
    idDescription: 'Id of the alert.',
    path: (value) => p`/security/alerts_v2/${value}`,
    scopes: ['SecurityAlert.Read.All'],
  }),
  listTool({
    name: 'security_list_incidents',
    category: 'security',
    title: 'List security incidents',
    description: 'Incidents in Microsoft Defender XDR: groups of related alerts, newest first.',
    path: '/security/incidents',
    scopes: ['SecurityIncident.Read.All'],
    select: ['id', 'displayName', 'severity', 'status', 'classification', 'determination', 'assignedTo', 'createdDateTime', 'lastUpdateDateTime', 'incidentWebUrl'],
    orderby: 'createdDateTime desc',
    defaultTop: 20,
    maxTop: 50,
    filterHelp: "E.g. status eq 'active', severity eq 'high', assignedTo eq 'a@contoso.com'.",
    keywords: ['defender', 'xdr', 'soc', 'attack', 'breach'],
  }),
  ...admin('security', [
    {
      name: 'security_get_incident',
      access: 'read',
      title: 'Show a security incident',
      description: 'One incident with a summary of the alerts in it.',
      input: { incident: id('Id of the incident.') },
      required: ['incident'],
      scopes: ['SecurityIncident.Read.All'],
      async run(graph, a) {
        const found = await graph.json({ path: p`/security/incidents/${a.incident}`, query: { $expand: 'alerts' } });
        return {
          json: {
            ...found,
            alerts: (found.alerts ?? []).map((alert: any) => ({ id: alert.id, title: alert.title, severity: alert.severity, status: alert.status, category: alert.category, serviceSource: alert.serviceSource, createdDateTime: alert.createdDateTime })),
          },
        };
      },
    },
  ]),
  listTool({
    name: 'security_list_risky_users',
    category: 'security',
    title: 'List risky users',
    description: 'Users Entra ID Protection considers at risk, with the level and state of the risk. Needs Entra ID P2.',
    path: '/identityProtection/riskyUsers',
    scopes: ['IdentityRiskyUser.Read.All'],
    select: ['id', 'userDisplayName', 'userPrincipalName', 'riskLevel', 'riskState', 'riskDetail', 'riskLastUpdatedDateTime', 'isDeleted'],
    filterHelp: "E.g. riskState eq 'atRisk', riskLevel eq 'high'.",
    keywords: ['identity protection', 'compromised', 'leaked credentials', 'at risk'],
  }),
  listTool({
    name: 'security_list_risk_detections',
    category: 'security',
    title: 'List risk detections',
    description: 'What Entra ID Protection detected: unfamiliar sign-in properties, impossible travel, leaked credentials, anonymous IP addresses and the like, per user. Needs Entra ID P2.',
    path: '/identityProtection/riskDetections',
    scopes: ['IdentityRiskEvent.Read.All'],
    select: ['id', 'userDisplayName', 'userPrincipalName', 'userId', 'riskEventType', 'riskLevel', 'riskState', 'riskDetail', 'detectedDateTime', 'activity', 'ipAddress', 'location', 'source'],
    filterHelp: "E.g. userPrincipalName eq 'a@contoso.com', riskLevel eq 'high', detectedDateTime ge 2026-01-01T00:00:00Z.",
    keywords: ['identity protection', 'impossible travel', 'anonymous ip', 'leaked credentials', 'suspicious sign-in'],
  }),
  ...admin('security', [
    {
      name: 'security_get_secure_score',
      access: 'read',
      title: 'Show the Secure Score',
      description: 'The tenant\'s latest Microsoft Secure Score: current and maximum, how it compares, and with includeControls the score of each control.',
      input: { includeControls: flag('Also list each control with its score.') },
      scopes: ['SecurityEvents.Read.All'],
      keywords: ['security posture', 'score', 'recommendations', 'benchmark'],
      async run(graph, a) {
        const page = await graph.list({ path: '/security/secureScores', query: { $top: 1 } });
        const score = page.value[0];
        if (!score) return { json: { message: 'No Secure Score is available for this tenant yet.' } };
        return {
          json: {
            date: score.createdDateTime,
            current: score.currentScore,
            max: score.maxScore,
            percent: score.maxScore ? Math.round((score.currentScore / score.maxScore) * 1000) / 10 : undefined,
            licensedUsers: score.licensedUserCount,
            comparisons: (score.averageComparativeScores ?? []).map((entry: any) => ({ basis: entry.basis, average: entry.averageScore })),
            ...(a.includeControls
              ? { controls: (score.controlScores ?? []).map((control: any) => ({ name: control.controlName, category: control.controlCategory, score: control.score, ...(control.scoreInPercentage !== undefined ? { percent: control.scoreInPercentage } : {}) })) }
              : {}),
          },
        };
      },
    },
    {
      name: 'security_run_hunting_query',
      access: 'read',
      title: 'Run an advanced hunting query',
      description:
        'Runs a KQL query over Microsoft Defender XDR advanced hunting data (DeviceProcessEvents, EmailEvents, IdentityLogonEvents, CloudAppEvents and so on), up to 30 days back. Read-only. Put "| take N" in the query to keep the answer small.',
      input: {
        query: text('The KQL query.', 10000),
        timespan: { type: 'string', pattern: '^P(T?\\d+[DHM])+$', description: 'How far back to look, as an ISO 8601 duration, e.g. P7D or PT12H. Default P30D.' },
      },
      required: ['query'],
      scopes: ['ThreatHunting.Read.All'],
      keywords: ['kql', 'kusto', 'defender', 'threat hunting', 'xdr', 'query logs'],
      async run(graph, a) {
        const { data } = await graph.call({ method: 'POST', path: '/security/runHuntingQuery', body: { Query: a.query, ...(a.timespan ? { Timespan: a.timespan } : {}) } });
        return { json: { columns: (data?.schema ?? []).map((column: any) => `${column.name}:${column.type}`), value: data?.results ?? [] } };
      },
    },
    {
      name: 'security_update_alert',
      access: 'write',
      title: 'Triage a security alert',
      description: 'Sets the status, classification, determination or assignee of an alert, and can add a comment to it.',
      input: {
        alert: id('Id of the alert.'),
        status: { type: 'string', enum: ['new', 'inProgress', 'resolved'] },
        classification,
        determination,
        assignedTo: { type: 'string', format: 'email', description: 'Who is working on it.' },
        comment: text('A note added to the alert.', 4000),
      },
      required: ['alert'],
      scopes: ['SecurityAlert.ReadWrite.All'],
      keywords: ['defender', 'resolve alert', 'close alert', 'assign', 'false positive', 'triage'],
      async run(graph, a) {
        const { alert, comment, ...changes } = a;
        if (!Object.keys(changes).length && !comment) throw new ArgumentError('Give at least one thing to change, or a comment.');
        if (Object.keys(changes).length) await graph.json({ method: 'PATCH', path: p`/security/alerts_v2/${alert}`, body: changes });
        if (comment) await graph.json({ method: 'POST', path: p`/security/alerts_v2/${alert}/comments`, body: [{ '@odata.type': 'microsoft.graph.security.alertComment', comment }] });
        return done('Alert updated.');
      },
    },
    {
      name: 'security_update_incident',
      access: 'write',
      title: 'Triage a security incident',
      description: 'Sets the status, classification, determination, assignee or tags of an incident.',
      input: {
        incident: id('Id of the incident.'),
        status: { type: 'string', enum: ['active', 'inProgress', 'resolved'] },
        classification,
        determination,
        assignedTo: { type: 'string', format: 'email', description: 'Who is working on it.' },
        customTags: { type: 'array', maxItems: 20, items: { type: 'string', maxLength: 100 }, description: 'Replaces the incident\'s tags.' },
        resolvingComment: text('Why it was resolved.', 4000),
      },
      required: ['incident'],
      scopes: ['SecurityIncident.ReadWrite.All'],
      keywords: ['defender', 'resolve incident', 'close incident', 'assign', 'triage'],
      async run(graph, a) {
        const { incident, ...changes } = a;
        if (!Object.keys(changes).length) throw new ArgumentError('Give at least one thing to change.');
        await graph.json({ method: 'PATCH', path: p`/security/incidents/${incident}`, body: changes });
        return done('Incident updated.');
      },
    },
    {
      name: 'security_confirm_users_compromised',
      access: 'execute',
      title: 'Mark users as compromised',
      description: 'Tells Entra ID Protection these users are compromised, setting their risk to high. Risk-based conditional access then blocks them or forces a password change, whichever the tenant has set up.',
      input: { userIds },
      required: ['userIds'],
      scopes: ['IdentityRiskyUser.ReadWrite.All'],
      keywords: ['identity protection', 'compromised', 'breach', 'incident response', 'risk'],
      async run(graph, a) {
        await graph.json({ method: 'POST', path: '/identityProtection/riskyUsers/confirmCompromised', body: { userIds: a.userIds } });
        return done('Marked as compromised.');
      },
    },
    {
      name: 'security_dismiss_user_risk',
      access: 'execute',
      title: 'Dismiss user risk',
      description: 'Clears the risk Entra ID Protection holds against these users, so risk-based policies stop applying to them. Only once the risk has been looked into and found safe.',
      input: { userIds },
      required: ['userIds'],
      scopes: ['IdentityRiskyUser.ReadWrite.All'],
      keywords: ['identity protection', 'false positive', 'clear risk', 'unblock'],
      async run(graph, a) {
        await graph.json({ method: 'POST', path: '/identityProtection/riskyUsers/dismiss', body: { userIds: a.userIds } });
        return done('Risk dismissed.');
      },
    },
  ]),
];

// --- service health ---------------------------------------------------------

export const serviceAdminTools: ToolSpec[] = [
  ...admin('service', [
    {
      name: 'service_list_health',
      access: 'read',
      title: 'Show Microsoft 365 service health',
      description: 'The current health of each Microsoft 365 service in the tenant. With onlyUnhealthy, just the ones that are not operating normally.',
      input: { onlyUnhealthy: flag('Leave out services that are healthy.') },
      scopes: ['ServiceHealth.Read.All'],
      keywords: ['outage', 'status', 'is it down', 'degraded', 'exchange online', 'teams', 'sharepoint'],
      async run(graph, a) {
        const page = await graph.list({ path: '/admin/serviceAnnouncement/healthOverviews', query: { $select: 'id,service,status' } });
        const value = a.onlyUnhealthy ? page.value.filter((entry) => entry.status !== 'serviceOperational') : page.value;
        return { json: { value } };
      },
    },
    {
      name: 'service_list_issues',
      access: 'read',
      title: 'List service incidents and advisories',
      description: 'Microsoft 365 service incidents and advisories affecting the tenant, newest first. Open ones only unless includeResolved is set.',
      input: {
        service: text('Only this service, e.g. "Exchange Online", "Microsoft Teams", "SharePoint Online".', 100),
        includeResolved: flag('Also list resolved issues.'),
        includeUpdates: flag('Include Microsoft\'s posted updates on each issue (long).'),
        top: top(20, 50),
        cursor,
      },
      scopes: ['ServiceHealth.Read.All'],
      keywords: ['outage', 'incident', 'advisory', 'degradation', 'known issue', 'service health'],
      async run(graph, a) {
        const filter = [a.includeResolved ? undefined : 'isResolved eq false', a.service ? `service eq ${quote(a.service)}` : undefined].filter(Boolean).join(' and ');
        const page = await graph.list({
          path: '/admin/serviceAnnouncement/issues',
          query: {
            $filter: filter || undefined,
            $orderby: 'startDateTime desc',
            $top: a.top ?? 20,
            $select: `id,title,service,feature,classification,status,isResolved,startDateTime,endDateTime,lastModifiedDateTime,impactDescription${a.includeUpdates ? ',posts' : ''}`,
          },
          cursor: a.cursor,
        });
        return { json: page };
      },
    },
  ]),
  listTool({
    name: 'service_list_messages',
    category: 'service',
    title: 'List message centre posts',
    description: 'Microsoft 365 message centre: announced changes, new features, retirements and actions required of administrators.',
    path: '/admin/serviceAnnouncement/messages',
    scopes: ['ServiceMessage.Read.All'],
    select: ['id', 'title', 'services', 'category', 'severity', 'tags', 'isMajorChange', 'actionRequiredByDateTime', 'startDateTime', 'lastModifiedDateTime'],
    orderby: 'lastModifiedDateTime desc',
    defaultTop: 20,
    maxTop: 50,
    filterHelp: "E.g. isMajorChange eq true, 'Microsoft Teams' in services, category eq 'planForChange'. Add \"body\" to select for the full text.",
    keywords: ['message center', 'announcements', 'upcoming changes', 'roadmap', 'deprecation', 'retirement'],
  }),
];

// --- reports ----------------------------------------------------------------

const USAGE_REPORTS = [
  'getOffice365ActiveUserDetail', 'getOffice365ActiveUserCounts', 'getOffice365ServicesUserCounts', 'getOffice365ActivationsUserDetail', 'getM365AppUserDetail',
  'getEmailActivityUserDetail', 'getEmailActivityCounts', 'getEmailAppUsageUserDetail', 'getMailboxUsageDetail', 'getMailboxUsageStorage',
  'getOneDriveActivityUserDetail', 'getOneDriveUsageAccountDetail', 'getOneDriveUsageStorage',
  'getSharePointActivityUserDetail', 'getSharePointSiteUsageDetail', 'getSharePointSiteUsageStorage',
  'getTeamsUserActivityUserDetail', 'getTeamsUserActivityCounts', 'getTeamsDeviceUsageUserDetail', 'getTeamsTeamActivityDetail',
  'getOffice365GroupsActivityDetail', 'getYammerActivityUserDetail',
];
// These two take no period.
const NO_PERIOD = new Set(['getOffice365ActivationsUserDetail']);

export const reportAdminTools: ToolSpec[] = [
  ...admin('reports', [
    {
      name: 'reports_get_usage',
      access: 'read',
      title: 'Get a Microsoft 365 usage report',
      description:
        'One of the Microsoft 365 usage reports as CSV: active users, mailbox sizes, mail activity, OneDrive and SharePoint usage, Teams activity, app usage, licence activations. ' +
        'Long reports are paged: follow the note at the end. Names may be hidden if the tenant has turned on report anonymisation.',
      input: {
        report: { type: 'string', enum: USAGE_REPORTS, description: 'Which report.' },
        period: { type: 'string', enum: ['D7', 'D30', 'D90', 'D180'], description: 'How many days it covers (default D7).' },
        offset: { type: 'integer', minimum: 0, description: 'Character to start from (default 0).' },
      },
      required: ['report'],
      scopes: ['Reports.Read.All'],
      keywords: ['usage', 'activity', 'adoption', 'mailbox size', 'storage', 'inactive users', 'last activity', 'csv', 'statistics'],
      async run(graph, a) {
        if (!USAGE_REPORTS.includes(a.report)) throw new ArgumentError('Unknown report.');
        const path = NO_PERIOD.has(a.report) ? `/reports/${a.report}` : `/reports/${a.report}(period='${a.period ?? 'D7'}')`;
        const { bytes } = await graph.download({ path });
        return renderFile(bytes, `${a.report}.csv`, 'text/csv', { offset: a.offset, maxChars: graph.maxResponseChars });
      },
    },
  ]),
  listTool({
    name: 'reports_list_mfa_registration',
    category: 'reports',
    title: 'List MFA registration per user',
    description: 'For each user: whether they have registered for and are capable of MFA, passwordless sign-in and self-service password reset, and with which methods. Needs Entra ID P1.',
    path: '/reports/authenticationMethods/userRegistrationDetails',
    scopes: ['AuditLog.Read.All'],
    select: ['id', 'userPrincipalName', 'userDisplayName', 'userType', 'isAdmin', 'isMfaRegistered', 'isMfaCapable', 'isPasswordlessCapable', 'isSsprRegistered', 'methodsRegistered', 'lastUpdatedDateTime'],
    filterHelp: "E.g. isMfaRegistered eq false, isAdmin eq true and isMfaCapable eq false, userType eq 'member'.",
    keywords: ['mfa status', 'multi-factor', '2fa', 'who has no mfa', 'registration', 'sspr', 'passwordless'],
  }),
];

// --- generic read -----------------------------------------------------------

const SAFE_PATH = /^(\/[A-Za-z0-9._~!$'()*,;=:@-]+)+$/;

export const graphAdminTools: ToolSpec[] = admin('graph', [
  {
    name: 'graph_get',
    access: 'read',
    title: 'Read anything from Microsoft Graph',
    description:
      'A read-only GET on any Microsoft Graph path, for what no other tool covers. It can only read, and only what the signed-in administrator and this app\'s granted permissions allow. ' +
      'Prefer a named tool when there is one. Collections are paged with nextCursor.',
    input: {
      path: { type: 'string', minLength: 2, maxLength: 1000, description: 'Path after the version, e.g. /identity/conditionalAccess/authenticationStrengths/policies or /users/{id}/authentication/methods. No query string: use the other arguments.' },
      apiVersion: { type: 'string', enum: ['v1.0', 'beta'], description: 'Default v1.0. Beta has more, and may change without notice.' },
      select: text('$select: properties to return, comma-separated. Ask only for what is needed.', 1000),
      filter: text('$filter expression.', 2000),
      expand: text('$expand expression.', 500),
      orderby: text('$orderby expression.', 300),
      search: text('$search expression, e.g. "displayName:finance". Sets advanced automatically.', 500),
      top: { type: 'integer', minimum: 1, maximum: 999, description: '$top: how many to return.' },
      count: flag('Ask for the total count ($count=true). Sets advanced automatically.'),
      advanced: flag('Send ConsistencyLevel: eventual, which directory objects need for some filters, $search and $count.'),
      cursor,
    },
    required: ['path'],
    // Whatever the path needs: this tool asks the Entra app for nothing of its own.
    scopes: [],
    keywords: ['api', 'raw', 'custom query', 'odata', 'endpoint', 'anything else', 'beta'],
    async run(graph, a) {
      const path = String(a.path);
      if (!SAFE_PATH.test(path)) throw new ArgumentError('"path" must start with "/" and hold only path segments: no query string, "%", spaces or "#". Use select, filter and the other arguments for the query.');
      if (path.split('/').some((part) => part === '.' || part === '..')) throw new ArgumentError('"path" must not contain "." or ".." segments.');
      if (/\/\$batch$|^\/\$batch/i.test(path)) throw new ArgumentError('Batch requests are not read-only and are not available here.');
      const advanced = a.advanced || a.count || a.search;
      const { data } = await graph.call({
        path,
        beta: a.apiVersion === 'beta',
        query: { $select: a.select, $filter: a.filter, $expand: a.expand, $orderby: a.orderby, $search: a.search, $top: a.top, $count: a.count ? 'true' : undefined },
        headers: advanced ? { ConsistencyLevel: 'eventual' } : undefined,
        cursor: a.cursor,
      });
      if (data === undefined) return { json: { message: 'Microsoft Graph answered without JSON. This tool reads JSON resources only.' } };
      if (Array.isArray(data?.value)) {
        const next = typeof data['@odata.nextLink'] === 'string' && data['@odata.nextLink'].includes('?') ? data['@odata.nextLink'].slice(data['@odata.nextLink'].indexOf('?') + 1) : undefined;
        return { json: { value: clean(data.value), ...(typeof data['@odata.count'] === 'number' ? { count: data['@odata.count'] } : {}), ...(next ? { nextCursor: next } : {}) } };
      }
      return { json: clean(data) };
    },
  },
]);
