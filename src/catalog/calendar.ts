/** Outlook calendar for the signed-in person: events, availability and replies to invitations. */
import type { Graph } from '../graph.ts';
import { itemBody } from '../html.ts';
import { ArgumentError } from '../schema.ts';
import type { JsonSchema, ToolSpec } from '../types.ts';
import { bodyType, clip, cursor, dateTime, done, emails, flag, id, p, person, quote, text, timeZone, top, utc, zonedTime } from './helpers.ts';

const READ = ['Calendars.Read'];
const WRITE = ['Calendars.ReadWrite'];

const eventId = id('Id of the event, from calendar_list_events.');
const calendarOwner: JsonSchema = {
  type: 'string',
  format: 'email',
  description: 'Address of someone whose calendar is shared with you. Omit for your own. Needs the Calendars.Read.Shared permission.',
};
const calendarId = id('Id of one of your calendars, from calendar_list_calendars. Omit for your default calendar.');

const SUMMARY =
  'id,subject,start,end,isAllDay,isCancelled,location,organizer,attendees,responseStatus,showAs,type,seriesMasterId,isOnlineMeeting,onlineMeeting,sensitivity,categories,bodyPreview,webLink';

function owner(args: { calendarOwner?: string }): string {
  return args.calendarOwner ? p`/users/${args.calendarOwner}` : '/me';
}

function summary(event: any): Record<string, unknown> {
  return {
    id: event.id,
    subject: event.subject,
    start: event.start,
    end: event.end,
    ...(event.isAllDay ? { isAllDay: true } : {}),
    ...(event.isCancelled ? { isCancelled: true } : {}),
    ...(event.location?.displayName ? { location: event.location.displayName } : {}),
    organizer: person(event.organizer),
    attendees: (event.attendees ?? []).map((entry: any) => ({ who: person(entry), type: entry.type, response: entry.status?.response })),
    myResponse: event.responseStatus?.response,
    showAs: event.showAs,
    ...(event.type && event.type !== 'singleInstance' ? { type: event.type, seriesMasterId: event.seriesMasterId } : {}),
    ...(event.onlineMeeting?.joinUrl ? { joinUrl: event.onlineMeeting.joinUrl } : {}),
    ...(event.sensitivity && event.sensitivity !== 'normal' ? { sensitivity: event.sensitivity } : {}),
    ...(event.categories?.length ? { categories: event.categories } : {}),
    ...(event.bodyPreview ? { preview: event.bodyPreview } : {}),
    webLink: event.webLink,
  };
}

const attendees: JsonSchema = {
  type: 'array',
  maxItems: 50,
  description: 'Who to invite. Each is sent an invitation.',
  items: {
    type: 'object',
    properties: {
      email: { type: 'string', format: 'email' },
      name: { type: 'string', maxLength: 256 },
      type: { type: 'string', enum: ['required', 'optional', 'resource'], description: 'required (default), optional, or resource for a room.' },
    },
    required: ['email'],
    additionalProperties: false,
  },
};

const recurrence: JsonSchema = {
  type: 'object',
  description: 'Repeats the event as one series. Give endDate or occurrences, not both; with neither it repeats without end.',
  properties: {
    frequency: { type: 'string', enum: ['daily', 'weekly', 'monthly', 'yearly'], description: 'monthly and yearly repeat on the date of the first event.' },
    interval: { type: 'integer', minimum: 1, maximum: 99, description: 'Every how many days, weeks, months or years (default 1).' },
    daysOfWeek: {
      type: 'array',
      minItems: 1,
      maxItems: 7,
      items: { type: 'string', enum: ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'] },
      description: 'For weekly: which days. Defaults to the day of the first event.',
    },
    endDate: { type: 'string', pattern: '^\\d{4}-\\d{2}-\\d{2}$', description: 'Last date it can fall on, YYYY-MM-DD.' },
    occurrences: { type: 'integer', minimum: 1, maximum: 999, description: 'How many times it happens.' },
  },
  required: ['frequency'],
  additionalProperties: false,
};

const EVENT_FIELDS: Record<string, JsonSchema> = {
  subject: text('Title of the event.', 255),
  start: zonedTime('When it starts.'),
  end: zonedTime('When it ends.'),
  isAllDay: flag('An all-day event. Start and end must then be midnight.'),
  location: text('Where it is.', 512),
  body: { type: 'string', maxLength: 500_000, description: 'Description of the event.' },
  bodyType,
  attendees,
  isOnlineMeeting: flag('Add a Teams meeting to the event.'),
  showAs: { type: 'string', enum: ['free', 'tentative', 'busy', 'oof', 'workingElsewhere'], description: 'How the time shows on your calendar.' },
  sensitivity: { type: 'string', enum: ['normal', 'personal', 'private', 'confidential'] },
  importance: { type: 'string', enum: ['low', 'normal', 'high'] },
  reminderMinutes: { type: 'integer', minimum: 0, maximum: 40_320, description: 'Remind this many minutes before the start.' },
  categories: { type: 'array', maxItems: 20, items: text('Category name.', 255), description: 'Category names to tag the event with.' },
  recurrence,
};

const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];

function pattern(rule: any, start: { dateTime: string }): Record<string, unknown> {
  const [year, month, day] = start.dateTime.slice(0, 10).split('-').map(Number) as [number, number, number];
  const interval = rule.interval ?? 1;
  const startDate = start.dateTime.slice(0, 10);
  if (rule.endDate && rule.occurrences) throw new ArgumentError('Give recurrence.endDate or recurrence.occurrences, not both.');
  const range = rule.endDate
    ? { type: 'endDate', startDate, endDate: rule.endDate }
    : rule.occurrences
      ? { type: 'numbered', startDate, numberOfOccurrences: rule.occurrences }
      : { type: 'noEnd', startDate };
  // The weekday of a calendar date does not depend on the time zone.
  const weekday = WEEKDAYS[new Date(Date.UTC(year, month - 1, day)).getUTCDay()]!;
  const patterns: Record<string, Record<string, unknown>> = {
    daily: { type: 'daily', interval },
    weekly: { type: 'weekly', interval, daysOfWeek: rule.daysOfWeek ?? [weekday], firstDayOfWeek: 'sunday' },
    monthly: { type: 'absoluteMonthly', interval, dayOfMonth: day },
    yearly: { type: 'absoluteYearly', interval, dayOfMonth: day, month },
  };
  return { pattern: patterns[rule.frequency], range };
}

/** The Graph event for a tool's arguments. Only what was given is set, so the same code serves create and update. */
function eventBody(a: any, existingStart?: { dateTime: string }): Record<string, unknown> {
  if (a.bodyType && a.body === undefined) throw new ArgumentError('"bodyType" needs "body".');
  const start = a.start ?? existingStart;
  if (a.recurrence && !start) throw new ArgumentError('"recurrence" needs "start".');
  return {
    ...(a.subject !== undefined ? { subject: a.subject } : {}),
    ...(a.start ? { start: a.start } : {}),
    ...(a.end ? { end: a.end } : {}),
    ...(a.isAllDay !== undefined ? { isAllDay: a.isAllDay } : {}),
    ...(a.location !== undefined ? { location: { displayName: a.location } } : {}),
    ...(a.body !== undefined ? { body: itemBody(a) } : {}),
    ...(a.attendees ? { attendees: a.attendees.map((entry: any) => ({ emailAddress: { address: entry.email, ...(entry.name ? { name: entry.name } : {}) }, type: entry.type ?? 'required' })) } : {}),
    ...(a.isOnlineMeeting !== undefined ? { isOnlineMeeting: a.isOnlineMeeting, ...(a.isOnlineMeeting ? { onlineMeetingProvider: 'teamsForBusiness' } : {}) } : {}),
    ...(a.showAs ? { showAs: a.showAs } : {}),
    ...(a.sensitivity ? { sensitivity: a.sensitivity } : {}),
    ...(a.importance ? { importance: a.importance } : {}),
    ...(a.reminderMinutes !== undefined ? { isReminderOn: true, reminderMinutesBeforeStart: a.reminderMinutes } : {}),
    ...(a.categories ? { categories: a.categories } : {}),
    ...(a.recurrence ? { recurrence: pattern(a.recurrence, start) } : {}),
  };
}

function zone(a: { timeZone?: string }): Record<string, string> {
  return { Prefer: `outlook.timezone="${(a.timeZone ?? 'UTC').replace(/["\\]/g, '')}"` };
}

async function findTimes(graph: Graph, a: any): Promise<unknown> {
  if (Date.parse(a.end) <= Date.parse(a.start)) throw new ArgumentError('"end" must be after "start".');
  const found = await graph.json({
    method: 'POST',
    path: '/me/findMeetingTimes',
    headers: zone(a),
    body: {
      attendees: (a.attendees ?? []).map((address: string) => ({ emailAddress: { address }, type: 'required' })),
      timeConstraint: {
        // Any hour of the day: the caller knows better than a default of working hours which slots suit.
        activityDomain: 'unrestricted',
        timeSlots: [{ start: { dateTime: utc(a.start).replace(/Z$/, ''), timeZone: 'UTC' }, end: { dateTime: utc(a.end).replace(/Z$/, ''), timeZone: 'UTC' } }],
      },
      meetingDuration: `PT${a.durationMinutes ?? 60}M`,
      maxCandidates: a.maxCandidates ?? 5,
      isOrganizerOptional: a.isOrganizerOptional ?? false,
      returnSuggestionReasons: true,
    },
  });
  return {
    ...(found.emptySuggestionsReason ? { noSuggestionsBecause: found.emptySuggestionsReason } : {}),
    suggestions: (found.meetingTimeSuggestions ?? []).map((entry: any) => ({
      start: entry.meetingTimeSlot?.start,
      end: entry.meetingTimeSlot?.end,
      confidence: entry.confidence,
      organizerAvailability: entry.organizerAvailability,
      attendees: (entry.attendeeAvailability ?? []).map((who: any) => ({ who: person(who.attendee), availability: who.availability })),
      reason: entry.suggestionReason,
    })),
  };
}

const tools: Omit<ToolSpec, 'profile' | 'category'>[] = [
  {
    name: 'calendar_list_events',
    access: 'read',
    title: 'List calendar events',
    description:
      'Events between two times, earliest first, with each occurrence of a repeating event listed on its own. Defaults to the next 7 days. Times come back in "timeZone" (default UTC): show them with their zone.',
    input: {
      start: dateTime('Start of the range (default: now).'),
      end: dateTime('End of the range (default: 7 days after start).'),
      query: text('Only events whose title contains this.', 200),
      calendarId,
      calendarOwner,
      timeZone,
      top: top(25, 100),
      cursor,
    },
    scopes: READ,
    keywords: ['meetings', 'meeting', 'schedule', 'agenda', 'appointments', 'today', 'tomorrow', 'week', 'outlook', 'search'],
    async run(graph, a) {
      const start = a.start ? utc(a.start) : utc(new Date().toISOString());
      const end = a.end ? utc(a.end) : utc(new Date(Date.parse(start) + 7 * 86_400_000).toISOString());
      if (Date.parse(end) <= Date.parse(start)) throw new ArgumentError('"end" must be after "start".');
      const path = `${owner(a)}${a.calendarId ? p`/calendars/${a.calendarId}` : ''}/calendarView`;
      const page = await graph.list({
        path,
        query: {
          startDateTime: start,
          endDateTime: end,
          $select: SUMMARY,
          $orderby: 'start/dateTime',
          $top: a.top ?? 25,
          $filter: a.query ? `contains(subject,${quote(a.query)})` : undefined,
        },
        cursor: a.cursor,
        headers: zone(a),
      });
      return { json: { ...page, value: page.value.map(summary) } };
    },
  },
  {
    name: 'calendar_get_event',
    access: 'read',
    title: 'Read an event',
    description: 'Everything about one event: its description as plain text, attendees and their replies, the repeat pattern and the meeting link.',
    input: { eventId, calendarOwner, timeZone },
    required: ['eventId'],
    scopes: READ,
    keywords: ['meeting', 'details', 'attendees', 'invite'],
    async run(graph, a) {
      const found = await graph.json({
        path: `${owner(a)}${p`/events/${a.eventId}`}`,
        query: { $select: `${SUMMARY},body,recurrence,createdDateTime,lastModifiedDateTime,hasAttachments,isOrganizer,responseRequested` },
        headers: { Prefer: `${zone(a).Prefer}, outlook.body-content-type="text"` },
      });
      return {
        json: {
          ...summary(found),
          isOrganizer: found.isOrganizer,
          ...(found.recurrence ? { recurrence: found.recurrence } : {}),
          hasAttachments: found.hasAttachments,
          created: found.createdDateTime,
          modified: found.lastModifiedDateTime,
          preview: undefined,
          body: clip(found.body?.content, 30_000),
        },
      };
    },
  },
  {
    name: 'calendar_list_calendars',
    access: 'read',
    title: 'List calendars',
    description: 'Your calendars, including ones shared with you that you added, with their ids and whether you can edit them.',
    input: {},
    scopes: READ,
    keywords: ['shared calendar', 'calendars'],
    async run(graph) {
      return { json: await graph.list({ path: '/me/calendars', query: { $select: 'id,name,isDefaultCalendar,canEdit,owner', $top: 100 } }) };
    },
  },
  {
    name: 'calendar_find_meeting_times',
    access: 'read',
    title: 'Find times when everyone is free',
    description:
      'Suggests meeting times between two times when you and the given people are free, best first. Suggestions are not limited to working hours. Times come back in "timeZone" (default UTC), in the form calendar_create_event takes.',
    input: {
      attendees: emails('Who else must be free. Omit to look at your own calendar only.'),
      start: dateTime('Start of the range to search.'),
      end: dateTime('End of the range to search.'),
      durationMinutes: { type: 'integer', minimum: 15, maximum: 480, description: 'Length of the meeting in minutes (default 60).' },
      maxCandidates: { type: 'integer', minimum: 1, maximum: 50, description: 'How many suggestions to return (default 5).' },
      isOrganizerOptional: flag('Whether you may miss the meeting (default false).'),
      timeZone,
    },
    required: ['start', 'end'],
    scopes: ['Calendars.Read.Shared'],
    keywords: ['availability', 'available', 'free', 'slot', 'schedule', 'book', 'when'],
    async run(graph, a) {
      return { json: await findTimes(graph, a) };
    },
  },
  {
    name: 'calendar_get_schedule',
    access: 'read',
    title: 'Show free and busy times',
    description: 'The free/busy schedule of up to 20 people, rooms or yourself between two times: each busy block with its status, and the subject where you are allowed to see it.',
    input: {
      schedules: { ...emails('Addresses of the people or rooms.', 20), minItems: 1 },
      start: dateTime('Start of the range.'),
      end: dateTime('End of the range.'),
      timeZone,
    },
    required: ['schedules', 'start', 'end'],
    scopes: ['Calendars.Read'],
    keywords: ['availability', 'busy', 'free', 'room', 'colleague'],
    async run(graph, a) {
      if (Date.parse(a.end) <= Date.parse(a.start)) throw new ArgumentError('"end" must be after "start".');
      const found = await graph.json({
        method: 'POST',
        path: '/me/calendar/getSchedule',
        headers: zone(a),
        body: {
          schedules: a.schedules,
          startTime: { dateTime: utc(a.start).replace(/Z$/, ''), timeZone: 'UTC' },
          endTime: { dateTime: utc(a.end).replace(/Z$/, ''), timeZone: 'UTC' },
          availabilityViewInterval: 30,
        },
      });
      return {
        json: {
          value: (found.value ?? []).map((entry: any) => ({
            who: entry.scheduleId,
            ...(entry.error ? { error: entry.error.message } : {}),
            workingHours: entry.workingHours ? { days: entry.workingHours.daysOfWeek, start: entry.workingHours.startTime, end: entry.workingHours.endTime, timeZone: entry.workingHours.timeZone?.name } : undefined,
            busy: (entry.scheduleItems ?? []).map((item: any) => ({ status: item.status, start: item.start, end: item.end, ...(item.subject ? { subject: item.subject } : {}), ...(item.location ? { location: item.location } : {}) })),
          })),
        },
      };
    },
  },

  // --- write --------------------------------------------------------------
  {
    name: 'calendar_create_event',
    access: 'write',
    title: 'Create an event',
    description: 'Adds an event to your calendar. If it has attendees, each of them is sent an invitation straight away. Give start and end in the person\'s own time zone, not UTC.',
    input: { ...EVENT_FIELDS, calendarId },
    required: ['subject', 'start', 'end'],
    scopes: WRITE,
    keywords: ['meeting', 'schedule', 'book', 'invite', 'appointment', 'teams meeting', 'recurring'],
    async run(graph, a) {
      const created = await graph.json({ method: 'POST', path: a.calendarId ? p`/me/calendars/${a.calendarId}/events` : '/me/events', body: eventBody(a) });
      return done(a.attendees?.length ? `Event created and ${a.attendees.length} invitation${a.attendees.length === 1 ? '' : 's'} sent.` : 'Event created.', {
        id: created.id,
        webLink: created.webLink,
        ...(created.onlineMeeting?.joinUrl ? { joinUrl: created.onlineMeeting.joinUrl } : {}),
      });
    },
  },
  {
    name: 'calendar_update_event',
    access: 'write',
    title: 'Change an event',
    description:
      'Changes the given fields of an event. A field left out stays as it is; "attendees" replaces the whole list. If you organize the event and it has attendees, they are sent an update.',
    input: { eventId, ...EVENT_FIELDS },
    required: ['eventId'],
    scopes: WRITE,
    keywords: ['meeting', 'reschedule', 'move', 'edit', 'rename'],
    async run(graph, a) {
      const { eventId: target, ...fields } = a;
      const existing = fields.recurrence && !fields.start ? (await graph.json({ path: p`/me/events/${target}`, query: { $select: 'start' } })).start : undefined;
      const body = eventBody(fields, existing);
      if (!Object.keys(body).length) throw new ArgumentError('Say what to change.');
      const updated = await graph.json({ method: 'PATCH', path: p`/me/events/${target}`, body });
      return done('Event updated.', { id: updated.id, webLink: updated.webLink });
    },
  },

  // --- send ---------------------------------------------------------------
  {
    name: 'calendar_respond_to_event',
    access: 'send',
    title: 'Answer a meeting invitation',
    description:
      'Accepts, tentatively accepts or declines an invitation, and by default tells the organizer. Declining removes the event from your calendar. Only for events someone else organizes.',
    input: {
      eventId,
      response: { type: 'string', enum: ['accept', 'tentative', 'decline'] },
      comment: text('A note to the organizer.', 1024),
      sendResponse: flag('Whether to tell the organizer (default true).'),
      proposedNewTime: {
        type: 'object',
        description: 'Suggest another time. Only with tentative or decline.',
        properties: { start: zonedTime('Proposed start.'), end: zonedTime('Proposed end.') },
        required: ['start', 'end'],
        additionalProperties: false,
      },
    },
    required: ['eventId', 'response'],
    scopes: WRITE,
    keywords: ['rsvp', 'accept', 'decline', 'tentative', 'invite', 'meeting'],
    async run(graph, a) {
      const send = a.sendResponse ?? true;
      if (!send && (a.comment || a.proposedNewTime)) throw new ArgumentError('"comment" and "proposedNewTime" need sendResponse to be true.');
      if (a.proposedNewTime && a.response === 'accept') throw new ArgumentError('"proposedNewTime" only goes with tentative or decline.');
      const action = a.response === 'accept' ? 'accept' : a.response === 'decline' ? 'decline' : 'tentativelyAccept';
      await graph.json({
        method: 'POST',
        path: `${p`/me/events/${a.eventId}`}/${action}`,
        body: { sendResponse: send, ...(a.comment ? { comment: a.comment } : {}), ...(a.proposedNewTime ? { proposedNewTime: a.proposedNewTime } : {}) },
      });
      return done(`Response recorded: ${a.response}.${send ? ' The organizer was told.' : ''}`);
    },
  },

  // --- delete -------------------------------------------------------------
  {
    name: 'calendar_delete_event',
    access: 'delete',
    title: 'Delete or cancel an event',
    description:
      'Removes an event from your calendar. If you organize it and it has attendees, they are sent a cancellation, with "message" if you give one. For an event someone else organizes, use calendar_respond_to_event to decline instead.',
    input: { eventId, message: text('A note to the attendees in the cancellation. Only for events you organize.', 5000) },
    required: ['eventId'],
    scopes: WRITE,
    keywords: ['meeting', 'cancel', 'remove'],
    async run(graph, a) {
      if (a.message) {
        await graph.json({ method: 'POST', path: p`/me/events/${a.eventId}/cancel`, body: { comment: a.message } });
        return done('Event cancelled and the attendees told.');
      }
      await graph.json({ method: 'DELETE', path: p`/me/events/${a.eventId}` });
      return done('Event deleted.');
    },
  },
];

export const calendarTools: ToolSpec[] = tools.map((tool) => ({ ...tool, profile: 'user', category: 'calendar' }));
