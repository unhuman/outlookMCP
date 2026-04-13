import https from 'https';
import fetch from 'node-fetch';
import { AuthManager } from './auth-manager.js';
import { ConfigManager } from './config-manager.js';

export interface Attendee {
  name: string;
  email: string;
  response: string; // accepted | declined | tentativelyAccepted | notResponded | none
  type: string;     // required | optional | resource
}

export interface CalendarEvent {
  id: string;
  subject: string;
  organizer: { name: string; email: string };
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  location: string;
  isAllDay: boolean;
  isOnlineMeeting: boolean;
  joinUrl: string | null;
  responseStatus: string;
  bodyPreview: string;
  isCancelled: boolean;
  attendees: Attendee[];
}

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

const SELECT_FIELDS = [
  'id',
  'subject',
  'organizer',
  'start',
  'end',
  'location',
  'isAllDay',
  'isOnlineMeeting',
  'onlineMeeting',
  'bodyPreview',
  'responseStatus',
  'isCancelled',
  'attendees',
].join(',');

export class OutlookClient {
  private authManager: AuthManager;
  private agent: https.Agent | undefined;

  constructor(authManager: AuthManager, config: ConfigManager) {
    this.authManager = authManager;
    if (config.ignoreCertValidation) {
      this.agent = new https.Agent({ rejectUnauthorized: false });
      process.stderr.write('[OutlookMCP] SSL certificate validation disabled.\n');
    }
  }

  async getCalendarEvents(
    startDate: Date,
    endDate: Date,
    maxResults = 50
  ): Promise<CalendarEvent[]> {
    const token = await this.authManager.getAccessToken();

    const params = new URLSearchParams({
      startDateTime: startDate.toISOString(),
      endDateTime: endDate.toISOString(),
      $select: SELECT_FIELDS,
      $top: String(Math.min(maxResults, 100)),
    });

    const url = `${GRAPH_BASE}/me/calendarView?${params.toString()}`;

    const response = await fetch(url, {
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json',
      },
      agent: this.agent,
    });

    if (!response.ok) {
      const body = await response.text();
      throw new Error(`Graph API error ${response.status}: ${body}`);
    }

    const data = (await response.json()) as { value?: unknown[] };
    return (data.value ?? []).map(parseEvent);
  }
}

function parseAttendee(raw: unknown): Attendee {
  const a = raw as Record<string, unknown>;
  const email = (a['emailAddress'] as Record<string, string> | undefined) ?? {};
  const status = (a['status'] as Record<string, string> | undefined) ?? {};
  return {
    name: email['name'] ?? '',
    email: email['address'] ?? '',
    response: status['response'] ?? 'none',
    type: String(a['type'] ?? 'required'),
  };
}

function parseEvent(raw: unknown): CalendarEvent {
  const e = raw as Record<string, unknown>;

  const orgEmail = (
    (e['organizer'] as Record<string, unknown> | undefined)?.['emailAddress'] as
      | Record<string, string>
      | undefined
  ) ?? {};

  const location =
    ((e['location'] as Record<string, string> | undefined)?.['displayName']) ?? '';

  const joinUrl =
    ((e['onlineMeeting'] as Record<string, string> | null | undefined)?.['joinUrl']) ??
    null;

  const responseStatus =
    ((e['responseStatus'] as Record<string, string> | undefined)?.['response']) ?? 'none';

  const attendees = Array.isArray(e['attendees'])
    ? (e['attendees'] as unknown[]).map(parseAttendee)
    : [];

  return {
    id: String(e['id'] ?? ''),
    subject: String(e['subject'] ?? '(No subject)'),
    organizer: {
      name: orgEmail['name'] ?? '',
      email: orgEmail['address'] ?? '',
    },
    start: e['start'] as { dateTime: string; timeZone: string },
    end: e['end'] as { dateTime: string; timeZone: string },
    location,
    isAllDay: Boolean(e['isAllDay']),
    isOnlineMeeting: Boolean(e['isOnlineMeeting']),
    joinUrl,
    responseStatus,
    bodyPreview: String(e['bodyPreview'] ?? ''),
    isCancelled: Boolean(e['isCancelled']),
    attendees,
  };
}
