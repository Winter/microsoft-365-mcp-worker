/** Who you are and who you work with: your profile, the people around you, the directory. */
import type { ToolSpec } from '../types.ts';
import { id, p, searchPhrase, text, top } from './helpers.ts';

const PERSON = 'id,displayName,givenName,surname,mail,userPrincipalName,jobTitle,department,officeLocation,businessPhones,mobilePhone';

const tools: Omit<ToolSpec, 'profile' | 'category'>[] = [
  {
    name: 'profile_get_me',
    access: 'read',
    title: 'Show who is signed in',
    description: 'Your own profile: name, address, job title, department, office, manager, and your mailbox time zone and working hours.',
    input: {},
    scopes: ['User.Read'],
    keywords: ['whoami', 'me', 'my profile', 'my account', 'time zone', 'working hours', 'manager'],
    async run(graph) {
      const [me, manager, mailbox] = await Promise.all([
        graph.json({ path: '/me', query: { $select: `${PERSON},preferredLanguage,usageLocation` } }),
        // No manager, or no permission to see one, is not a failure of this tool.
        graph.json({ path: '/me/manager', query: { $select: 'id,displayName,mail,jobTitle' } }).catch(() => undefined),
        graph.json({ path: '/me/mailboxSettings', query: { $select: 'timeZone,workingHours,language' } }).catch(() => undefined),
      ]);
      return {
        json: {
          ...me,
          ...(manager ? { manager } : {}),
          ...(mailbox?.timeZone ? { timeZone: mailbox.timeZone } : {}),
          ...(mailbox?.workingHours ? { workingHours: { days: mailbox.workingHours.daysOfWeek, start: mailbox.workingHours.startTime, end: mailbox.workingHours.endTime, timeZone: mailbox.workingHours.timeZone?.name } } : {}),
        },
      };
    },
  },
  {
    name: 'people_search',
    access: 'read',
    title: 'Find people you work with',
    description:
      'Finds people by name or address, ranked by how much you work with them: colleagues first, then your contacts. The quickest way to turn a name into an address. ' +
      'For someone you have never dealt with use people_search_directory.',
    input: { query: text('Name or address, or part of one.', 200), top: top(10, 25) },
    required: ['query'],
    scopes: ['People.Read'],
    keywords: ['contact', 'colleague', 'coworker', 'email address', 'lookup', 'who is', 'resolve name'],
    async run(graph, a) {
      const page = await graph.list({
        path: '/me/people',
        query: { $search: searchPhrase(a.query), $top: a.top ?? 10, $select: 'id,displayName,scoredEmailAddresses,userPrincipalName,jobTitle,department,officeLocation,companyName,personType' },
      });
      return {
        json: {
          value: page.value.map((entry) => ({
            id: entry.id,
            name: entry.displayName,
            email: entry.scoredEmailAddresses?.[0]?.address ?? entry.userPrincipalName,
            ...(entry.jobTitle ? { jobTitle: entry.jobTitle } : {}),
            ...(entry.department ? { department: entry.department } : {}),
            ...(entry.officeLocation ? { office: entry.officeLocation } : {}),
            ...(entry.companyName ? { company: entry.companyName } : {}),
            kind: entry.personType?.subclass ?? entry.personType?.class,
          })),
        },
      };
    },
  },
  {
    name: 'people_search_directory',
    access: 'read',
    title: 'Search the company directory',
    description: 'Looks up anyone in your organization by name or address, whether or not you have worked with them. Shows what the directory lets every member see.',
    input: { query: text('Name or address, or the start of one.', 200), top: top(10, 25) },
    required: ['query'],
    scopes: ['User.ReadBasic.All'],
    keywords: ['directory', 'address book', 'gal', 'employee', 'colleague', 'lookup', 'who is'],
    async run(graph, a) {
      const page = await graph.list({
        path: '/users',
        query: {
          $search: ['displayName', 'mail', 'userPrincipalName'].map((field) => searchPhrase(`${field}:${a.query}`)).join(' OR '),
          $select: 'id,displayName,mail,userPrincipalName,jobTitle,department,officeLocation',
          $top: a.top ?? 10,
        },
        headers: { ConsistencyLevel: 'eventual' },
      });
      return { json: { value: page.value } };
    },
  },
  {
    name: 'people_get_user',
    access: 'read',
    title: 'Show a colleague',
    description: 'The directory profile of one person in your organization, with their manager.',
    input: { user: id('Their sign-in address or directory id.') },
    required: ['user'],
    scopes: ['User.ReadBasic.All'],
    keywords: ['directory', 'profile', 'manager', 'job title', 'department', 'phone'],
    async run(graph, a) {
      const [user, manager] = await Promise.all([
        graph.json({ path: p`/users/${a.user}`, query: { $select: PERSON } }),
        graph.json({ path: p`/users/${a.user}/manager`, query: { $select: 'id,displayName,mail,jobTitle' } }).catch(() => undefined),
      ]);
      return { json: { ...user, ...(manager ? { manager } : {}) } };
    },
  },
];

export const peopleTools: ToolSpec[] = tools.map((tool) => ({ ...tool, profile: 'user', category: 'people' }));
